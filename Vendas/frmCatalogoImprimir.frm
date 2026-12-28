VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmCatalogoImprimir 
   Caption         =   "Imprimir "
   ClientHeight    =   4425
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7905
   LinkTopic       =   "Form2"
   ScaleHeight     =   4425
   ScaleWidth      =   7905
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1005
      Left            =   90
      TabIndex        =   1
      Top             =   3360
      Width           =   7650
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar"
         Height          =   765
         Left            =   3915
         Picture         =   "frmCatalogoImprimir.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   765
         Index           =   3
         Left            =   1995
         Picture         =   "frmCatalogoImprimir.frx":0C02
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   180
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   840
         Left            =   30
         TabIndex        =   4
         Top             =   120
         Width           =   7590
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Critérios de pesquisa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3225
      Left            =   120
      TabIndex        =   0
      Top             =   105
      Width           =   7635
      Begin Crystal.CrystalReport crCatalogo 
         Left            =   750
         Top             =   2340
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "catalogo.rpt"
         WindowTitle     =   "Catálogo"
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
      End
      Begin VB.Frame Frame3 
         Caption         =   "Situação de Estoque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1290
         Left            =   1425
         TabIndex        =   7
         Top             =   1485
         Width           =   5400
         Begin VB.OptionButton opTodos 
            Caption         =   "Todos"
            Height          =   210
            Left            =   4020
            TabIndex        =   11
            Top             =   600
            Value           =   -1  'True
            Width           =   1110
         End
         Begin VB.OptionButton opZerado 
            Caption         =   "Zerado"
            Height          =   210
            Left            =   2750
            TabIndex        =   10
            Top             =   600
            Width           =   1110
         End
         Begin VB.OptionButton opNegativo 
            Caption         =   "Negativo"
            Height          =   210
            Left            =   1480
            TabIndex        =   9
            Top             =   600
            Width           =   1110
         End
         Begin VB.OptionButton opPositivo 
            Caption         =   "Positivo"
            Height          =   210
            Left            =   210
            TabIndex        =   8
            Top             =   600
            Width           =   1110
         End
      End
      Begin MSDataListLib.DataCombo dcGrupo 
         Height          =   315
         Left            =   1365
         TabIndex        =   6
         Top             =   330
         Width           =   6030
         _ExtentX        =   10636
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "TODOS"
      End
      Begin MSDataListLib.DataCombo dcSubgrupo 
         Height          =   315
         Left            =   1365
         TabIndex        =   13
         Top             =   840
         Width           =   6030
         _ExtentX        =   10636
         _ExtentY        =   556
         _Version        =   393216
         Text            =   "TODOS"
      End
      Begin VB.Label Label2 
         Caption         =   "Subgrupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   180
         TabIndex        =   12
         Top             =   885
         Width           =   1290
      End
      Begin VB.Label Label1 
         Caption         =   "Grupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   180
         TabIndex        =   5
         Top             =   390
         Width           =   1290
      End
   End
End
Attribute VB_Name = "frmCatalogoImprimir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public idCatalogo As Integer

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdImprimir_Click(Index As Integer)
On Error GoTo sdkjdk


Dim cSituacaoEstoque As String

If opTodos.Value Then
   cSituacaoEstoque = "TODOS"
ElseIf opNegativo.Value Then
    cSituacaoEstoque = "NEGATIVO"
ElseIf opPositivo.Value Then
    cSituacaoEstoque = "POSITIVO"
ElseIf opZerado.Value Then
    cSituacaoEstoque = "ZERADO"
End If

LogarRelatorio crCatalogo

crCatalogo.ParameterFields(0) = "idcatalogo;" & idCatalogo & ";true"
crCatalogo.ParameterFields(1) = "situacaoestoque;" & cSituacaoEstoque & ";true"
crCatalogo.ParameterFields(2) = "grupp;" & IIf(IsNumeric(dcGrupo.BoundText), dcGrupo.BoundText, "0") & ";true"
crCatalogo.ParameterFields(3) = "subgrupo;" & IIf(IsNumeric(dcSubgrupo.BoundText), dcSubgrupo.BoundText, "0") & ";true"
crCatalogo.Action = 1

Exit Sub
sdkjdk:
MsgBox Err.Description
End Sub

Private Sub DataCombo1_Click(Area As Integer)

End Sub

Private Sub DataCombo1_GotFocus()

End Sub

Private Sub dcGrupo_LostFocus()
If Len(Trim(dcGrupo)) = 0 Then
   dcGrupo = "TODOS"
End If
End Sub

Private Sub dcSubgrupo_GotFocus()
On Error GoTo sdkjdk

If IsNumeric(dcGrupo.BoundText) Then

 Set dcSubgrupo.RowSource = frmCatalogo.dDAoCat.GerarResultSet("select s.codigo,s.descricao from subgrupo s , grupo g where g.chaveunica=s.codgrupo   and g.codigo=" & dcGrupo.BoundText & " order by s.descricao")
 dcSubgrupo.ListField = "descricao"
 dcSubgrupo.BoundColumn = "codigo"
Else
    Set dcSubgrupo.RowSource = Nothing
 
 End If
 
 

Exit Sub
sdkjdk:
MsgBox Err.Description
End Sub

Private Sub dcSubgrupo_LostFocus()
If Len(Trim(dcSubgrupo)) = 0 Then
    dcSubgrupo = "TODOS"
End If
End Sub

Private Sub Form_Activate()
If Not iniciarUI() Then
   Unload Me
End If
End Sub

Private Function iniciarUI() As Boolean
On Error GoTo sdkjdk

 Set dcGrupo.RowSource = frmCatalogo.dDAoCat.GerarResultSet("select codigo,descricao from grupo where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by descricao")
 dcGrupo.ListField = "descricao"
 dcGrupo.BoundColumn = "codigo"
 
 

iniciarUI = True

Exit Function
sdkjdk:
MsgBox Err.Description
End Function

