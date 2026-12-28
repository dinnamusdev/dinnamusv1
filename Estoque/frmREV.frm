VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmREV 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relação de Estoque de Vacinas - REV"
   ClientHeight    =   3645
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3645
   ScaleWidth      =   5775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Parametros do Relatório"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3300
      Left            =   105
      TabIndex        =   6
      Top             =   135
      Width           =   5550
      Begin Crystal.CrystalReport crREV 
         Left            =   4215
         Top             =   630
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "estoque_rev.rpt"
         WindowTitle     =   "REV - Relação de Estoque de Vacinas"
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   1
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSDataListLib.DataCombo dcProdutos 
         Height          =   315
         Left            =   1350
         TabIndex        =   2
         Top             =   1470
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.CommandButton cmdFehar 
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
         Height          =   525
         Left            =   3105
         TabIndex        =   5
         Top             =   2535
         Width           =   1950
      End
      Begin VB.CommandButton cmdExibirRel 
         Caption         =   "Consultar Relatório"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   675
         TabIndex        =   4
         Top             =   2535
         Width           =   1950
      End
      Begin MSMask.MaskEdBox mskDataInicial 
         Height          =   315
         Left            =   1350
         TabIndex        =   0
         Top             =   525
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDataFinal 
         Height          =   315
         Left            =   1350
         TabIndex        =   1
         Top             =   1035
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "99/99/9999"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dcLotes 
         Height          =   315
         Left            =   1335
         TabIndex        =   3
         Top             =   1860
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.Label Label4 
         Caption         =   "Lote"
         Height          =   240
         Left            =   150
         TabIndex        =   10
         Top             =   1920
         Width           =   1185
      End
      Begin VB.Label Label3 
         Caption         =   "Produto"
         Height          =   240
         Left            =   180
         TabIndex        =   9
         Top             =   1515
         Width           =   1185
      End
      Begin VB.Label Label2 
         Caption         =   "Data Final"
         Height          =   240
         Left            =   165
         TabIndex        =   8
         Top             =   1080
         Width           =   1185
      End
      Begin VB.Label Label1 
         Caption         =   "Data Inicial"
         Height          =   240
         Left            =   180
         TabIndex        =   7
         Top             =   570
         Width           =   1185
      End
   End
End
Attribute VB_Name = "frmREV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDaoDinnnamus As New DAO_DINNAMUS.Conexao
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub cmdExibirRel_Click()
On Error GoTo kjkdjsk

If Not ValidaDadosParametros() Then Exit Sub

With crREV
    .ParameterFields(0) = "Produto;" & dcProdutos.BoundText & ";True"
    .ParameterFields(1) = "DataInicial;Date(" & Format(mskDataInicial, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    .ParameterFields(2) = "DataFinal;Date(" & Format(mskDataFinal, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    .ParameterFields(3) = "idLote;" & dcLotes.BoundText & ";True"
End With


LogarRelatorio crREV

crREV.Action = 1

Exit Sub

kjkdjsk:
MsgBox Err.Description
End Sub
Function ValidaDadosParametros() As Boolean
On Error GoTo kdjsdks

If Not IsDate(mskDataInicial) Then
   MsgBox "Informe uma data inicial válida !!!", vbInformation, Me.Caption
   Exit Function
End If

If Not IsDate(mskDataFinal) Then
   MsgBox "Informe uma data final válida !!!", vbInformation, Me.Caption
   Exit Function
End If

If Not IsNumeric(dcProdutos.BoundText) Then
   MsgBox "Informe um produto válido", vbInformation, Me.Caption
   Exit Function
End If

ValidaDadosParametros = True


Exit Function
kdjsdks:
MsgBox Err.Description
End Function

Private Sub cmdFehar_Click()
Unload Me
End Sub

Private Sub dcLotes_GotFocus()
On Error GoTo kdjskdj

If IsNumeric(dcProdutos.BoundText) Then
    Set dcLotes.RowSource = dDaoDinnnamus.GerarResultSet("select idLote from itensgradeproduto_lotes igl where igl.idProduto=" & dcProdutos.BoundText)
    dcLotes.ListField = "idLote"
    dcLotes.BoundColumn = "idLote"
Else
    Set dcLotes.RowSource = Nothing
End If

Exit Sub
kdjskdj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
dDaoDinnnamus.AbrirConexaoUniversal True
Inicializa_UI
End Sub

Function Inicializa_UI()
On Error GoTo kjdkjsdkj

Set dcProdutos.RowSource = dDaoDinnnamus.GerarResultSet("select  ig.chaveunica,cp.nome from cadproduto cp    inner join Itensgradeproduto ig on cp.chaveunica=ig.codigo where cp.loja=" & Form1.lojaAtual.Recordset!codigo & " AND LOTE=1 order by cp.nome")
dcProdutos.ListField = "nome"
dcProdutos.BoundColumn = "chaveunica"



Set dcLotes.RowSource = dDaoDinnnamus.GerarResultSet("select idLote from itensgradeproduto_lotes igl where igl.idProduto=null")
dcLotes.ListField = "idLote"
dcLotes.BoundColumn = "idLote"


Exit Function
kjdkjsdkj:
MsgBox Err.Description

End Function

Private Sub Form_Unload(Cancel As Integer)
dDaoDinnnamus.FechaConexaoUniversal False, True
End Sub

