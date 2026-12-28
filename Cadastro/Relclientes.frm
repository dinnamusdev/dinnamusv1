VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form Relclientes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Clientes"
   ClientHeight    =   6015
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4785
   Icon            =   "Relclientes.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6015
   ScaleWidth      =   4785
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataListLib.DataCombo dcUF 
      Height          =   315
      Left            =   150
      TabIndex        =   7
      Top             =   3045
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin VB.CheckBox chkBloqueado 
      Caption         =   "Exibir Clientes Bloqueados"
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
      Left            =   120
      TabIndex        =   6
      Top             =   4380
      Width           =   3135
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Relclientes.frx":1CFA
      Height          =   1440
      Left            =   135
      TabIndex        =   2
      Top             =   480
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   2540
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "codigo"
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
         DataField       =   "DESCRICAO"
         Caption         =   "Status"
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
      BeginProperty Column02 
         DataField       =   "selecionado"
         Caption         =   "Selecionado"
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
            Locked          =   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   2039,811
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1124,787
         EndProperty
      EndProperty
   End
   Begin Crystal.CrystalReport relcliente 
      Left            =   4125
      Top             =   5280
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "clientes.rpt"
      WindowBorderStyle=   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   1770
      Picture         =   "Relclientes.frx":1D12
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5025
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc tabstatus 
      Height          =   375
      Left            =   330
      Top             =   5370
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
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
      RecordSource    =   "select * from tabelastatus"
      Caption         =   ""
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
   Begin MSDataListLib.DataCombo dcMunicipio 
      Height          =   315
      Left            =   1170
      TabIndex        =   8
      Top             =   3045
      Width           =   3360
      _ExtentX        =   5927
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcCliente 
      Height          =   315
      Left            =   135
      TabIndex        =   9
      Top             =   3750
      Width           =   4395
      _ExtentX        =   7752
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcVendedor 
      Height          =   315
      Left            =   165
      TabIndex        =   11
      Top             =   2295
      Width           =   4365
      _ExtentX        =   7699
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor"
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
      Left            =   165
      TabIndex        =   12
      Top             =   2025
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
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
      Left            =   150
      TabIndex        =   10
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1065
      Left            =   45
      TabIndex        =   5
      Top             =   4890
      Width           =   4590
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Municipio"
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
      Left            =   1155
      TabIndex        =   4
      Top             =   2790
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "UF"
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
      Left            =   150
      TabIndex        =   3
      Top             =   2775
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackColor       =   &H0080FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Status dos Clientes para Consulta"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   345
      Left            =   120
      TabIndex        =   0
      Top             =   165
      Width           =   3945
   End
End
Attribute VB_Name = "Relclientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public dDaoDinnamuSCliente As New DAO_DinnamuS.conexao

Private Sub Command1_Click()
    On Error GoTo skjdskj

cStringConsulta = ""

With tabstatus.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        cStringConsulta = ""
        i = 0
        nContador = 0
        lExec = 0
        While Not .EOF
              If Not IsNull(!selecionado) Then
                 If UCase(!selecionado) = "S" Then
                    nContador = nContador + 1
                   cStringConsulta = cStringConsulta & IIf(Len(Trim(cStringConsulta)) > 0, ",", "") & "'" & Trim(!descricao) & "'"
                   lExec = 1
                 End If
              End If
              .MoveNext
        Wend
        'cStringConsulta = Left(Trim(cStringConsulta), Len(Trim(cStringConsulta)) - 3)
     End If
End With
 
 
 



relcliente.ReportFileName = "Listagem de Clientes.rpt"

relcliente.ParameterFields(0) = "codvendedor;" & IIf(Not IsNumeric(dcVendedor.BoundText), "0", dcVendedor.BoundText) & ";true"
relcliente.ParameterFields(1) = "uf;" & dcUF.BoundText & ";true"
relcliente.ParameterFields(2) = "codmunicipio;" & IIf(IsNumeric(dcMunicipio.BoundText), dcMunicipio.BoundText, "0") & ";true"
relcliente.ParameterFields(3) = "codcliente;" & IIf(IsNumeric(dcCliente.BoundText), dcCliente.BoundText, "0") & ";true"
relcliente.ParameterFields(4) = "bloqueados;" & IIf(chkBloqueado.Value, "sim", "nao") & ";true"
relcliente.ParameterFields(5) = "status;" & cStringConsulta & ";true"

'visao.ParameterFields(2) = "DataInicial;Date(" & Format(datai, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
       
LogarRelatorio relcliente

'relcliente.SelectionFormula = cStringConsulta



'relcliente.GroupSelectionFormula = "COUNT({STATUS.CODSTATUS}, {CLIENTES.CODIGO})=" & nContador
relcliente.Action = 1
Exit Sub
skjdskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dcCliente_GotFocus()
iniciarCBClientes dcMunicipio.BoundText
End Sub

Private Sub dcMunicipio_Change()
Set dcCliente.RowSource = Nothing
dcCliente.BoundText = ""
End Sub

Private Sub dcMunicipio_GotFocus()
On Error GoTo skdjskj


iniciarCBMunicipio dcUF.BoundText

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub DataCombo1_Click(Area As Integer)

End Sub

Private Sub dcUF_Change()
    Set dcMunicipio.RowSource = Nothing
End Sub

Private Sub dcVendedor_Change()
dcVendedor_LostFocus
End Sub

Private Sub dcVendedor_LostFocus()
On Error GoTo jdksjdk


If IsNumeric(dcVendedor.BoundText) Then
   Set dcCliente.RowSource = Nothing
   dcCliente.BoundText = ""
   
   Set dcMunicipio.RowSource = Nothing
   dcMunicipio.BoundText = ""
   
   Set dcUF.RowSource = Nothing
   dcUF.BoundText = ""
   
   
   dcCliente.Enabled = False
   dcUF.Enabled = False
   dcMunicipio.Enabled = False
Else
 dcCliente.Enabled = True
   dcUF.Enabled = True
   dcMunicipio.Enabled = True
   
   iniciarCBUF
End If

Exit Sub
jdksjdk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo sdsdjks
With tabstatus.Recordset
If .RecordCount > 0 Then
    .MoveFirst
    While Not .EOF
               !selecionado = Null
               .Update
               .MoveNext
    Wend
    .MoveFirst
End If

iniciarCBVendedor

iniciarCBUF

End With
Exit Sub
sdsdjks:
MsgBox Err.Description
Resume Next
End Sub

Function iniciarCBVendedor() As Boolean
On Error GoTo skjdksjk


Dim sql As String

sql = "select distinct codigo,nome  " & _
    " from vendedor " & _
    " order by nome "


Set dcVendedor.RowSource = dDaoDinnamuSCliente.GerarResultSet(sql)
dcVendedor.BoundColumn = "codigo"
dcVendedor.ListField = "nome"
iniciarCBVendedor = True

Exit Function
skjdksjk:
MsgBox Err.Description
End Function
Function iniciarCBUF() As Boolean
On Error GoTo skjdksjk


Dim sql As String

sql = "select distinct c.UF  " & _
    " from clientes c, cep_municipio cp " & _
        " where c.codigocidade=cp.codigo "


Set dcUF.RowSource = dDaoDinnamuSCliente.GerarResultSet(sql)
dcUF.BoundColumn = "UF"
dcUF.ListField = "UF"
iniciarCBUF = True

Exit Function
skjdksjk:
MsgBox Err.Description
End Function
Function iniciarCBMunicipio(UF As String) As Boolean
On Error GoTo skjdksjk


Dim sql As String

sql = "select distinct c.codigocidade,c.UF,cp.municipio " & _
    " from clientes c, cep_municipio cp " & _
    " where c.codigocidade=cp.codigo and ltrim(rtrim(c.UF)) = '" & UF & "' order by cp.municipio"


Set dcMunicipio.RowSource = dDaoDinnamuSCliente.GerarResultSet(sql)
dcMunicipio.BoundColumn = "codigocidade"
dcMunicipio.ListField = "municipio"
iniciarCBMunicipio = True

Exit Function
skjdksjk:
MsgBox Err.Description
End Function


Function iniciarCBClientes(CodigoMunicipio As String) As Boolean
On Error GoTo skjdksjk


Dim sql As String

sql = "select distinct c.codigo,c.nome " & _
    " from clientes c  " & _
  IIf(Not IsNumeric(CodigoMunicipio), "", " where c.codigocidade=" & CodigoMunicipio) & " order by c.nome"


Set dcCliente.RowSource = dDaoDinnamuSCliente.GerarResultSet(sql)
dcCliente.BoundColumn = "codigo"
dcCliente.ListField = "nome"
iniciarCBClientes = True

Exit Function
skjdksjk:
MsgBox Err.Description
End Function

