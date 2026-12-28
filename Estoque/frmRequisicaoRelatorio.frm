VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmRequisicaoRelatorio 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatorio de Requisão"
   ClientHeight    =   2175
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4245
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2175
   ScaleWidth      =   4245
   StartUpPosition =   2  'CenterScreen
   Begin Crystal.CrystalReport Visao 
      Left            =   165
      Top             =   1650
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "requisicao.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowCloseBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Pesquisar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   960
      TabIndex        =   4
      Top             =   1440
      Width           =   2370
   End
   Begin VB.ComboBox cbSituacao 
      Height          =   315
      ItemData        =   "frmRequisicaoRelatorio.frx":0000
      Left            =   1065
      List            =   "frmRequisicaoRelatorio.frx":000D
      TabIndex        =   3
      Top             =   915
      Width           =   2940
   End
   Begin MSDataListLib.DataCombo dcVendedor 
      Height          =   315
      Left            =   1065
      TabIndex        =   2
      Top             =   540
      Width           =   2940
      _ExtentX        =   5186
      _ExtentY        =   556
      _Version        =   393216
      Text            =   ""
   End
   Begin MSMask.MaskEdBox mskDataInicial 
      Height          =   315
      Left            =   1065
      TabIndex        =   0
      Top             =   195
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox mskDataFinal 
      Height          =   315
      Left            =   2520
      TabIndex        =   1
      Top             =   195
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label Label3 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Situação"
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
      Left            =   75
      TabIndex        =   7
      Top             =   930
      Width           =   930
   End
   Begin VB.Label Label2 
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   90
      TabIndex        =   6
      Top             =   585
      Width           =   930
   End
   Begin VB.Label Label1 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Periodo"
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
      Left            =   105
      TabIndex        =   5
      Top             =   210
      Width           =   930
   End
End
Attribute VB_Name = "frmRequisicaoRelatorio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActivate As Boolean

Private Sub cbSituacao_LostFocus()
If Len(Trim(cbSituacao)) = 0 Then
    cbSituacao = "TODOS"
End If
End Sub

Private Sub Command1_Click()
On Error GoTo kjdksjdk

   LogarRelatorio Visao
   Visao.ParameterFields(0) = "DATAINICIAL;Date(" & Format(mskDataInicial, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
   Visao.ParameterFields(1) = "DATAFINAL;Date(" & Format(mskDataFinal, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
   Visao.ParameterFields(2) = "VENDEDOR;" & IIf(dcVendedor.BoundText = "TODOS", "0", dcVendedor.BoundText) & ";True"
   Visao.ParameterFields(3) = "SITUACAO;" & cbSituacao & ";True"
   Visao.Action = 1

Exit Sub
kjdksjdk:
MsgBox Err.Description
End Sub

Private Sub dcVendedor_LostFocus()
On Error GoTo skdjskj

If Not IsNumeric(dcVendedor.BoundText) Then
    dcVendedor = "TODOS"
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
    If Not bFormActivete Then
        IniciarUI
        bFormActivate = True
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Function IniciarUI() As Boolean
On Error GoTo sdjskj

Set dcVendedor.RowSource = frmRequisicaoMercadoria.dDaoReq.GerarResultSet("select codigo,nome from vendedor where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value)
dcVendedor.ListField = "nome"
dcVendedor.BoundColumn = "codigo"


IniciarUI = True


Exit Function
sdjskj:
MsgBox Err.Description


End Function
