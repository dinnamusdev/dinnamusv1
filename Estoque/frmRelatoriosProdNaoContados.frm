VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmRelatorioNaoContados 
   Caption         =   "Relatório de Produtos não Contados Pelo Inventários"
   ClientHeight    =   4680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6495
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   4680
   ScaleWidth      =   6495
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Inventários Realizados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4470
      Left            =   105
      TabIndex        =   0
      Top             =   165
      Width           =   6345
      Begin Crystal.CrystalReport crVisao 
         Left            =   4950
         Top             =   3735
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "naocontados.rpt"
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowAllowDrillDown=   -1  'True
         WindowShowCloseBtn=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.CommandButton cmdConsultarProdutos 
         Caption         =   "&Consultar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4755
         TabIndex        =   8
         Top             =   3855
         Width           =   1440
      End
      Begin VB.Frame Frame2 
         Caption         =   "Consultar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   165
         TabIndex        =   2
         Top             =   360
         Width           =   6030
         Begin VB.CommandButton cmdFiltrar 
            Caption         =   "&Filtrar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   3135
            TabIndex        =   7
            Top             =   270
            Width           =   1095
         End
         Begin MSMask.MaskEdBox mskDataInicial 
            Height          =   315
            Left            =   570
            TabIndex        =   4
            Top             =   270
            Width           =   1050
            _ExtentX        =   1852
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   8
            Mask            =   "99/99/99"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDataFinal 
            Height          =   315
            Left            =   1980
            TabIndex        =   6
            Top             =   270
            Width           =   1050
            _ExtentX        =   1852
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   8
            Mask            =   "99/99/99"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            Caption         =   "A"
            Height          =   195
            Left            =   1740
            TabIndex        =   5
            Top             =   300
            Width           =   240
         End
         Begin VB.Label Label1 
            Caption         =   "De:"
            Height          =   195
            Left            =   255
            TabIndex        =   3
            Top             =   300
            Width           =   570
         End
      End
      Begin MSDataGridLib.DataGrid dbgInventarios 
         Height          =   2490
         Left            =   165
         TabIndex        =   1
         Top             =   1320
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   4392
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
         ColumnCount     =   4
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
            DataField       =   "Data"
            Caption         =   "Data"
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
            DataField       =   "responsavel"
            Caption         =   "Responsável"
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
         BeginProperty Column03 
            DataField       =   "Marcar"
            Caption         =   "(*)"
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
            MarqueeStyle    =   3
            BeginProperty Column00 
               Locked          =   -1  'True
               ColumnWidth     =   1110,047
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   1214,929
            EndProperty
            BeginProperty Column02 
               Locked          =   -1  'True
               ColumnWidth     =   2670,236
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   315,213
            EndProperty
         EndProperty
      End
      Begin VB.Label Label3 
         Caption         =   "[Espaço] - Marcar/Desmarca o inventário"
         Height          =   195
         Left            =   195
         TabIndex        =   9
         Top             =   3915
         Width           =   3315
      End
   End
End
Attribute VB_Name = "frmRelatorioNaoContados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDao As New DAO_DinnamuS.conexao

Private Sub Command1_Click()

End Sub

Private Sub cmdConsultarProdutos_Click()
On Error GoTo skdjsk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgInventarios.DataSource
Dim cStringInventarios As String
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("marcar='*'")
        If .EOF Then
           MsgBox "Não foi escolhido nenhum inventário", vbInformation
        Else
            .MoveFirst
            While Not .EOF
                       If !marcar = "*" Then
                          cStringInventarios = cStringInventarios & IIf(Len(Trim(cStringInventarios)) > 0, ",", "") & !codigo
                       End If
                      .MoveNext
            Wend
            LogarRelatorio crVisao
            crVisao.ParameterFields(0) = "@cListaDeInventarios;" & cStringInventarios & ";true"
            crVisao.WindowShowGroupTree = True
            crVisao.Action = 1
            
        End If
        
     End If
End With



Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdFiltrar_Click()
On Error GoTo kdjskj

If Not IsDate(mskDataInicial) Then
    MsgBox "Informe um data inicial válida", vbExclamation
    Exit Sub
End If
If Not IsDate(mskDataFinal) Then
    MsgBox "Informe um data final válida", vbExclamation
    Exit Sub
End If

Set dbgInventarios.DataSource = FiltrarInventario(mskDataInicial, mskDataFinal)




Exit Sub
kdjskj:
MsgBox Err.Description
End Sub

Private Sub dbgInventarios_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgInventarios_KeyPress(KeyAscii As Integer)
On Error GoTo skdjsk

If KeyAscii = 32 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dbgInventarios.DataSource
   With rstTmp
        If IIf(IsNull(!marcar), "", !marcar) = "*" Then
           !marcar = ""
        Else
           !marcar = "*"
        End If
        .Update
   End With
   Set dbgInventarios.DataSource = rstTmp
End If
   



Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub dbgInventarios_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub Form_Activate()
mskDataInicial.SetFocus
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
        dDao.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
        dDao.FechaConexaoUniversal , True
End Sub


Function FiltrarInventario(dDataInicial As Date, dDataFinal As Date) As ADODB.Recordset
On Error GoTo dksjsjkjd
Dim rstTmp As New ADODB.Recordset
Dim rstTmpRetorno As New ADODB.Recordset
Set rstTmp = dDao.GerarResultSet("select * from dadosinvent where datainicio>='" & Format(dDataInicial, "mm/dd/yy") & "' and datainicio<='" & Format(dDataFinal, "mm/dd/yy") & "' and feito='P'")

Set rstTmpRetorno = TabelaTmp()


With rstTmp
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
       
                rstTmpRetorno.AddNew
                rstTmpRetorno!codigo = !codigo
                rstTmpRetorno!Responsavel = !Responsavel
                rstTmpRetorno!Data = !DataInicio
                rstTmpRetorno!marcar = ""
                rstTmpRetorno.Update
                
                .MoveNext
       Wend
    End If
End With

Set FiltrarInventario = rstTmpRetorno


Exit Function
dksjsjkjd:
MsgBox Err.Description
End Function


Function TabelaTmp() As ADODB.Recordset
On Error GoTo asdka
Dim rstTmp As New ADODB.Recordset

With rstTmp.Fields
    .Append "Codigo", adInteger, 8
    .Append "Responsavel", adVarChar, 100
    .Append "Data", adDBDate, 8
    .Append "Marcar", adVarChar, 1
End With

rstTmp.Open , , adOpenStatic, adLockOptimistic

Set TabelaTmp = rstTmp

Exit Function
asdka:
MsgBox Err.Description

End Function
