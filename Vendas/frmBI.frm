VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form frmBI 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "DinnamuS - Bussines Inteligence"
   ClientHeight    =   9435
   ClientLeft      =   45
   ClientTop       =   210
   ClientWidth     =   11370
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9435
   ScaleWidth      =   11370
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frameProgresso 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1485
      Left            =   3165
      TabIndex        =   5
      Top             =   6465
      Visible         =   0   'False
      Width           =   5235
      Begin ComctlLib.ProgressBar pbProgresso 
         Height          =   630
         Left            =   75
         TabIndex        =   6
         Top             =   405
         Width           =   5085
         _ExtentX        =   8969
         _ExtentY        =   1111
         _Version        =   327682
         Appearance      =   1
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CONSTRUINDO VISÃO ..... AGUARDE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   -15
         TabIndex        =   8
         Top             =   0
         Width           =   5280
      End
      Begin VB.Label lblMensagem 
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
         Left            =   75
         TabIndex        =   7
         Top             =   1050
         Width           =   5085
      End
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9450
      Left            =   15
      TabIndex        =   0
      Top             =   -30
      Width           =   11325
      Begin VB.CommandButton cmdSelecionar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Abrir Visão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   3315
         Picture         =   "frmBI.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   390
         Width           =   1365
      End
      Begin VB.CommandButton cmdEditarTemplate 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Templates Disponíveis"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   9615
         Picture         =   "frmBI.frx":054E
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   390
         Width           =   1365
      End
      Begin VB.CommandButton cmdSalvaVisao 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Salvar Template"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   7635
         Picture         =   "frmBI.frx":0A59
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   390
         Width           =   1365
      End
      Begin VB.CommandButton cmdFecharVisao 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Fechar Visão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   5475
         Picture         =   "frmBI.frx":0FB1
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   390
         Width           =   1365
      End
      Begin VB.CommandButton cmdExpandir 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Expandir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   5325
         Picture         =   "frmBI.frx":150D
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   8370
         Width           =   1365
      End
      Begin VB.CommandButton cmdRelatorio 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Relatório"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   9780
         Picture         =   "frmBI.frx":1965
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   8370
         Width           =   1365
      End
      Begin VB.CommandButton cmdVisualizar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Visualizar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   300
         Picture         =   "frmBI.frx":1E61
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   8370
         Width           =   1365
      End
      Begin VB.CommandButton cmdAlterarCampos 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Editar Dimensões"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   825
         Left            =   6150
         Picture         =   "frmBI.frx":22FB
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   1935
         Width           =   1635
      End
      Begin VB.TextBox txtCampo 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   825
         Left            =   7815
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   21
         Top             =   1950
         Width           =   3270
      End
      Begin VB.CommandButton cmdAlterarFiltro 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Editar &Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   240
         Picture         =   "frmBI.frx":2749
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   1920
         Width           =   1410
      End
      Begin VB.TextBox txtFiltroPadrao 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   1665
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   17
         Top             =   1920
         Width           =   4200
      End
      Begin VB.Frame Frame5 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1635
         Left            =   150
         TabIndex        =   9
         Top             =   2835
         Width           =   11100
         Begin VB.CommandButton cmdFiltroAdicional 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Definir F&iltros"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   9480
            Picture         =   "frmBI.frx":2C4B
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   390
            Width           =   1485
         End
         Begin MSDataGridLib.DataGrid dbgFiltrosDefinidos 
            Height          =   1020
            Left            =   120
            TabIndex        =   10
            Top             =   405
            Width           =   9330
            _ExtentX        =   16457
            _ExtentY        =   1799
            _Version        =   393216
            AllowUpdate     =   0   'False
            AllowArrows     =   -1  'True
            BackColor       =   14737632
            HeadLines       =   1
            RowHeight       =   13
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
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   1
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
               EndProperty
            EndProperty
         End
         Begin VB.Label Label3 
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " FILTROS DEFINIDOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   -15
            TabIndex        =   14
            Top             =   0
            Width           =   11115
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
            Height          =   1320
            Left            =   15
            TabIndex        =   11
            Top             =   270
            Width           =   11040
         End
      End
      Begin Crystal.CrystalReport crVisao 
         Left            =   10515
         Top             =   7350
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "BIVisao.rpt"
         WindowTitle     =   "BI DINNAMUS"
         WindowState     =   2
         PrintFileLinesPerPage=   60
      End
      Begin VB.Frame FrameVisaoResumida 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3900
         Left            =   150
         TabIndex        =   1
         Top             =   4320
         Width           =   11115
         Begin MSComctlLib.TreeView tvResultado 
            Height          =   3405
            Left            =   30
            TabIndex        =   2
            Top             =   435
            Width           =   11010
            _ExtentX        =   19420
            _ExtentY        =   6006
            _Version        =   393217
            LabelEdit       =   1
            LineStyle       =   1
            PathSeparator   =   "!#!"
            Style           =   7
            Appearance      =   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblTemplate 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Left            =   3195
            TabIndex        =   23
            Top             =   150
            Width           =   7890
         End
         Begin VB.Label Label5 
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " RESULTADO DA PESQUISA"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   330
            Left            =   0
            TabIndex        =   13
            Top             =   135
            Width           =   11115
         End
      End
      Begin VB.CommandButton cmdGravarVisao 
         Caption         =   "&Gravar Visão"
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
         Left            =   525
         TabIndex        =   4
         Top             =   6570
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.CommandButton cmdGrafico 
         Caption         =   "Grafico"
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
         Left            =   6180
         TabIndex        =   3
         Top             =   5580
         Visible         =   0   'False
         Width           =   1680
      End
      Begin MSDataListLib.DataCombo dcVisao 
         Height          =   480
         Left            =   255
         TabIndex        =   35
         Top             =   825
         Width           =   2850
         _ExtentX        =   5027
         _ExtentY        =   847
         _Version        =   393216
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label11 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1125
         Left            =   135
         TabIndex        =   27
         Top             =   8265
         Width           =   11115
      End
      Begin VB.Label Label9 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1125
         Left            =   3165
         TabIndex        =   37
         Top             =   315
         Width           =   7950
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "VISÕES DE DADOS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   255
         TabIndex        =   36
         Top             =   390
         Width           =   2835
      End
      Begin VB.Label Label14 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1320
         Left            =   150
         TabIndex        =   30
         Top             =   210
         Width           =   11085
      End
      Begin VB.Label Label13 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   840
         Left            =   150
         TabIndex        =   29
         Top             =   8535
         Width           =   6270
      End
      Begin VB.Label Label12 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " ORDENAR POR :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   28
         Top             =   8250
         Width           =   6285
      End
      Begin VB.Label Label8 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " DIMENSÕES SELECIONADAS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   6015
         TabIndex        =   20
         Top             =   1545
         Width           =   5220
      End
      Begin VB.Label Label7 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1005
         Left            =   6015
         TabIndex        =   19
         Top             =   1845
         Width           =   5205
      End
      Begin VB.Label Label6 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " PERIODO DEFINIDO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   16
         Top             =   1545
         Width           =   5865
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1005
         Left            =   150
         TabIndex        =   15
         Top             =   1830
         Width           =   5850
      End
   End
End
Attribute VB_Name = "frmBI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public bModificouTemplate As Boolean
Public idTemplateSalvo_Selecionado As Integer
Public NomeTemplateSalvo_Selecionado As String
Public rstFiltros_Definidos As New ADODB.Recordset
Public CamposGroupBy_Atual As String
Public rstTemplate_Atual As New ADODB.Recordset
Public cTextoGroupBy_Atual As String, cQueryPrincipal_Atual As String, cQueryTotalizadadoraOpcional_Atual As String
Public rstVisao As New ADODB.Recordset
Public cFiltroAdicionalEscolhido As String
Public clNomeValoresFiltros As Collection
Public clValoresFiltros As Collection
Private bFormActive As Boolean
Private maCapturarValoresFiltros As New CapturaValores
Private Sub cmdAlterarCampos_Click()
On Error GoTo dkjsdkjsk

If Not rstVisao Is Nothing Then
   
   Dim rstTemplate As New ADODB.Recordset
   'Set rstTmp = dbgResultado.DataSource
   'If rstVisao.AbsolutePosition > 0 Then
      Set rstTemplate = dcVisao.RowSource
      With rstTemplate
           .Find ("Id=" & dcVisao.BoundText)
      End With
      frmBI_Campos.cCamposMarcados = TratarNulo(txtCampo, "")
      frmBI_Campos.cCamposExcluidos = TratarNulo(rstTemplate.Fields("CamposExcluidos").Value, "") & " " & TratarNulo(rstTemplate.Fields("CamposSumarizados").Value, "")
      Set frmBI_Campos.rstQueryPrincipal = rstVisao
      Set frmBI_Campos.rstTemplate = rstTemplate
      frmBI_Campos.Show 1
      If frmBI_Campos.OK Then
         bModificouTemplate = True
         CamposGroupBy_Atual = frmBI_Campos.CamposGroupBy_Atual
         AtualizarVisao False
         tvResultado.Nodes.Clear
      End If
   'End If
End If
Exit Sub
dkjsdkjsk:
MsgBox Err.Description
End Sub

Private Sub cmdAtualizar_Click()
'Set dbgResultado.DataSource = BI_getDAO.GerarResultSet(txtQuery)
End Sub

Private Sub cmdFiltrar_Click()
On Error GoTo skdjskj
'Dim cQueryFiltros As String
'Dim cNovaQueryFiltrada As String
'cQueryFiltros = Filtro_Preparar(filtros)
'If Len(Trim(cQueryFiltros)) > 0 Then
'    'cNovaQueryFiltrada = BI_AlterarQueryPrincipal(txtQuery, cQueryFiltros)
'    If Len(Trim(cNovaQueryFiltrada)) > 0 Then
'       txtQuery = cNovaQueryFiltrada
'    End If
'End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdAlterarFiltro_Click()
On Error GoTo sjdskj

Dim nCodigoTemplate As Integer

If IsNumeric(dcVisao.BoundText) Then
    nCodigoTemplate = dcVisao.BoundText
    If nCodigoTemplate > 0 Then
       Dim rstTmp As New ADODB.Recordset
       Dim cRetorno As String
       Set rstTmp = dcVisao.RowSource
       cRetorno = Filtro_Preparar(rstTmp.Fields("filtros").Value)
       If Len(Trim(cRetorno)) > 0 Then
           filtros = cRetorno
           bModificouTemplate = True
           Dim cCamposNomeCompleto As String
           cCamposNomeCompleto = BI_PegarNomeCompletoCampo(rstTmp.Fields("queryprincipal").Value, txtCampo)
           AtualizarCampos_UI idTemplateSalvo_Selecionado, rstTmp, cCamposNomeCompleto, "", clValoresFiltros, , False
           tvResultado.Nodes.Clear
       End If
    End If
End If
Exit Sub
sjdskj:
MsgBox Err.Description

End Sub
Private Sub PreparaFiltrosPadrao()
On Error GoTo sjdskj

Dim nCodigoTemplate As Integer

If IsNumeric(dcVisao.BoundText) Then
    nCodigoTemplate = dcVisao.BoundText
    If nCodigoTemplate > 0 Then
       Dim rstTmp As New ADODB.Recordset
       Dim cRetorno As String
       Set rstTmp = dcVisao.RowSource
       'cRetorno = Filtro_Preparar(rstTmp.Fields("filtros").Value)
    End If
End If
Exit Sub
sjdskj:
MsgBox Err.Description

End Sub

Private Sub cmdEditarTemplate_Click()
On Error GoTo kdjskdjk
    Dim rstTmp As New ADODB.Recordset
    Dim nCodigVisao As Integer
    If IsNumeric(dcVisao.BoundText) Then
       nCodigVisao = CInt(dcVisao.BoundText)
    End If
    Set rstTmp = BI_TemplatesSalvos_Por_Visao(nCodigVisao)
    
    If rstTmp.RecordCount > 0 Then
       frmTemplateSalvos.nIDTemplate = nCodigVisao
       frmTemplateSalvos.Show 1
       idTemplateSalvo_Selecionado = frmTemplateSalvos.nIDTemplate_Salvo
       NomeTemplateSalvo_Selecionado = frmTemplateSalvos.NomeTemplate_Salvo
       nCodigVisao = frmTemplateSalvos.nIDTemplate
       If idTemplateSalvo_Selecionado = 0 Then
          Exit Sub
       End If
       dcVisao.BoundText = nCodigVisao
       lblTemplate = NomeTemplateSalvo_Selecionado
       cmdSelecionar_Click
       cmdEditarTemplate.Enabled = False
    Else
        MsgBox "NÃO EXISTEM NENHUM TEMPLATE SALVO NO BI", vbExclamation
    End If
    
  
    
Exit Sub
kdjskdjk:
MsgBox Err.Description
End Sub

Private Sub cmdExpandir_Click()
On Error GoTo sdjskj
If tvResultado.Nodes.Count > 0 Then
    If cmdExpandir.Caption = "Expandir" Then
        Expandir_Contrair tvResultado.Nodes(1), True
        cmdExpandir.Caption = "Contrair"
    Else
        Expandir_Contrair tvResultado.Nodes(1), False
        cmdExpandir.Caption = "Expandir"
    End If
    
End If



Exit Sub
sdjskj:
MsgBox Err.Description
End Sub
Function Expandir_Contrair(NoAtual As Node, status As Boolean) As Boolean
On Error GoTo skdsk
'Dim noAtual As Node

While (Not NoAtual Is Nothing)
      NoAtual.Expanded = status
      
      If Not NoAtual.Child Is Nothing Then
         Expandir_Contrair NoAtual.Child, status
      End If
      
      Set NoAtual = NoAtual.Next

Wend

Expandir_Contrair = True

Exit Function
skdsk:
MsgBox Err.Description
End Function

Private Sub cmdFecharVisao_Click()
On Error GoTo sdkjsk

If idTemplateSalvo_Selecionado > 0 And bModificouTemplate Then
    If MsgBox("FORAM FEITAS MODIFICAÇÕES NO TEMPLATE ATUAL" & vbCrLf & vbCrLf & "DESEJA SALVAR AS MODIFICAÇÕES FEITAS NO TEMPLATE?", vbQuestion + vbYesNo, "FECHAR TEMPLATE") = vbYes Then
         SalvarTemplate
    End If
End If

'BI_getDAO.DefazerTransacao
CamposGroupBy_Atual = ""
cTextoGroupBy_Atual = ""
cQueryPrincipal_Atual = ""
cQueryTotalizadadoraOpcional_Atual = ""

tvResultado.Nodes.Clear
txtFiltroPadrao = ""
txtFiltroAdicional = ""
txtCampo = ""
Liberar_Bloq_UI False
Inicializar_UI_DCVisao
dcVisao.BoundText = ""
dcVisao.Enabled = True
cmdSelecionar.Enabled = True
Set dbgFiltrosDefinidos.DataSource = Nothing
idTemplateSalvo = 0
lblTemplate = ""
idTemplateSalvo_Selecionado = 0
'BI_getDAO.IniciarTransaction
cmdEditarTemplate.Enabled = True
bModificouTemplate = False
Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub

Private Sub cmdFiltroAdicional_Click()
If IsNumeric(dcVisao.BoundText) Then
    'If tvResultado.Nodes.Count > 0 Then
    '    txtFiltroAdicional.FontBold = True
    '    txtValorCampoFiltroAdicional.FontBold = True
    '    AtualizarVisao True
    'End If
    Set frmFiltrar.rstFiltros = rstFiltros_Definidos
    frmFiltrar.nIDTemplate = CInt(dcVisao.BoundText)
    cCampos = CamposGroupBy_Atual
    frmFiltrar.Show 1
    If bModificouTemplate Then
        'bModificouTemplate = True
        tvResultado.Nodes.Clear
    End If
    
End If
End Sub

Private Sub cmdGrafico_Click()
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgResultadoSumarizada.DataSource
Set frmGrafico.rstResultado = rstTmp
frmGrafico.Show , Me
End Sub

Private Sub cmdQuerySumarizada_Click()
'AtualizarTreeView
End Sub
Function AtualizarTreeView_UI(rstTemplate As ADODB.Recordset, cTextoGroupBy As String, cTextoQuery As String, Optional bExpandirNos As Boolean, Optional cQueryTotalizadoraOpcional As String, Optional nOrdem As Integer) As Boolean
frameProgresso.Visible = True
'cmdSelecionar.Enabled = False
Liberar_Bloq_UI False
AtualizarTreeView_UI = AtualizarTreeView_UI_Acao(rstTemplate, cTextoGroupBy, cTextoQuery, bExpandirNos, cQueryTotalizadoraOpcional)
frameProgresso.Visible = False
Liberar_Bloq_UI True
'cmdSelecionar.Enabled = True
End Function
Function AtualizarTreeView_UI_Acao(rstTemplate As ADODB.Recordset, cTextoGroupBy As String, cTextoQuery As String, Optional bExpandirNos As Boolean, Optional cQueryTotalizadoraOpcional As String, Optional nOrdem As Integer) As Boolean
On Error GoTo skjdskj

Dim vrRetorno As Variant
Dim rstTmp As New ADODB.Recordset
Dim rstTmp_Sumarizados As New ADODB.Recordset
'Dim cTextoGroupBy As String
'Dim cTextoQuery As String
Dim cCamposExcluidos As String
Dim cCamposSumarizados As String
'cTextoGroupBy = TratarNulo(rstTemplate.Fields("CamposGroupBy").Value, "")
'cTextoQuery = TratarNulo(rstTemplate.Fields("QueryPrincipal").Value, "")
cCamposExcluidos = TratarNulo(rstTemplate.Fields("CamposExcluidos").Value, "")
cCamposSumarizados = TratarNulo(rstTemplate.Fields("CamposSumarizados").Value, "")

If Len(Trim(cTextoQuery)) = 0 Then Exit Function

If Len(Trim(cTextoGroupBy)) = 0 Then
   Dim nPosGroupBy As Integer
   nPosGroupBy = InStr(LCase(cTextoQuery), "group by")
   cTextoGroupBy = Replace(Mid(cTextoQuery, nPosGroupBy + 9, Len(cTextoQuery) - nPosGroupBy + 9), cCamposExcluidos & ",", "")
   If Len(Trim(cTextoGroupBy)) = 0 Then
      MsgBox "Template incompleto. Campos Group by Faltando", vbExclamation
     Exit Function
   End If
End If

If Len(Trim(cCamposSumarizados)) = 0 Then
   MsgBox "Template incompleto. Campos Sumarizados Faltando", vbExclamation
   Exit Function
   
End If

vrRetorno = Split(BI_SumarizarQuery(cTextoGroupBy, cTextoQuery, cCamposExcluidos, cCamposSumarizados, TratarNulo(rstTemplate.Fields("SumarizarAutomaticamente").Value, False), cQueryTotalizadoraOpcional, rstFiltros_Definidos, nOrdem), "!#!")

Set rstTmp = BI_getDAO.GerarResultSet(CStr(vrRetorno(0)))
'Set dbgResultadoSumarizada.DataSource = rstTmp
txtQuerySumarizada = vrRetorno(0)

pbProgresso.Min = 1
pbProgresso.Max = 100
lblMensagem = "GERANDO TOTALIZADORES DO RELATORIO...."
DoEvents
Set rstTmp_Sumarizados = BI_getDAO.GerarResultSet(CStr(vrRetorno(1)))
'Set dbgTotaisQuery.DataSource = rstTmp_Sumarizados
lblMensagem = "TOTALIZADORES DO RELATORIO GERADOS DO SUCESSO"
pbProgresso.Value = 100
txtQueryTotalizadora = vrRetorno(1)
DoEvents
If rstTmp.RecordCount = 0 Then
    tvResultado.Nodes.Clear
    MsgBox "Não existem registros que satisfação o critério informado", vbExclamation
    lblMensagem = ""
    pbProgresso.Value = 1
    
Else
    If Not RederizarTreeView(rstTmp, rstTmp_Sumarizados, bExpandirNos) Then Exit Function
End If

 


AtualizarTreeView = True

Exit Function
skjdskj:
MsgBox Err.Description


End Function

Private Sub Command2_Click()

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdLimparfiltro_Click()
If IsNumeric(dcVisao.BoundText) Then
    cFiltroAdicionalEscolhido = ""
    txtFiltroAdicional = ""
    txtValorCampoFiltroAdicional = ""
    txtFiltroAdicional.FontBold = False
    txtValorCampoFiltroAdicional.FontBold = False
    'AtualizarVisao
    
End If
End Sub

Private Sub cmdRelatorio_Click()
On Error GoTo dkfjskjd
If IsNumeric(dcVisao.BoundText) Then

 If tvResultado.Nodes.Count = 0 Then Exit Sub

Dim nIdRel As Long
nIdRel = -CDbl(Format(Time, "hhmmss"))

If BI_PrepararImpressao(tvResultado.Nodes, nIdRel) Then
    LogarRelatorio crVisao
    
    crVisao.ParameterFields(0) = "idrel;" & nIdRel & ";True"
    crVisao.ParameterFields(1) = "filtrodata;" & txtFiltroPadrao & ";True"
    crVisao.ParameterFields(2) = "visao;" & dcVisao & ";True"
    crVisao.ParameterFields(3) = "FiltroAdicional;;True"
    crVisao.Action = 1
    BI_ExcluirTempImpressao nIdRel
Else
    MsgBox "Não foi possível imprimir o relatorio", vbExclamation
End If
End If

Exit Sub
dkfjskjd:
MsgBox Err.Description
End Sub
Function BI_ExcluirTempImpressao(nIdRel As Long) As Boolean
On Error GoTo dkfjskjd

If BI_getDAO.IniciarTransaction Then

   If BI_getDAO.ExecutaSQL("delete from parrelatorios where codigo=" & nIdRel) Then
      BI_ExcluirTempImpressao = BI_getDAO.GravarTransacao
       
   Else
      BI_ExcluirTempImpressao = BI_getDAO.DefazerTransacao
   End If
End If

Exit Function
dkfjskjd:
MsgBox Err.Description

End Function

Function BI_PrepararImpressao(ndNodes As Nodes, nIdRel As Long) As Boolean
On Error GoTo dkfjskjd

If BI_getDAO.IniciarTransaction Then

   If BI_PrepararImpressao_Acao(ndNodes, nIdRel) Then
       BI_PrepararImpressao = BI_getDAO.GravarTransacao
       
   Else
      BI_PrepararImpressao = BI_getDAO.DefazerTransacao
   End If
End If

Exit Function
dkfjskjd:
MsgBox Err.Description

End Function

Function BI_PrepararImpressao_Acao(ndNodes As Nodes, nIdRel As Long) As Boolean
On Error GoTo dkfjskjd

Dim nNode As Node
Dim cTexto As String
Dim bIncluirNo As Boolean
Dim nAvancoNivel As Integer
For i = 1 To ndNodes.Count
    Set nNode = ndNodes(i)
    If nNode.Parent Is Nothing Then
      bIncluirNo = True
    Else
      bIncluirNo = nNode.Parent.Expanded
    End If
    If nNode.Key = "Principal_0" Or nNode.Key = "Principal_Total" Or bIncluirNo Then
      cTexto = ndNodes(i).Text & vbCrLf
      nAvancoNivel = UBound(Split(ndNodes(i).FullPath, "!#!"))
      cTexto = String(5 * nAvancoNivel, " ") & cTexto
      If Not BI_getDAO.ExecutaSQL("insert into parrelatorios(codigo,partextoG) values (" & nIdRel & ",'" & Replace(cTexto, "'", "") & "')") Then Exit Function
      
    End If
Next

BI_PrepararImpressao_Acao = True

Exit Function
dkfjskjd:
MsgBox Err.Description
Resume Next
End Function

Private Sub cmdSalvaVisao_Click()
On Error GoTo skdskdj

If MsgBox("Deseja salvar as Definições desta visão de negócio ?", vbQuestion + vbYesNo) = vbYes Then
    SalvarTemplate
    bModificouTemplate = False
End If


Exit Sub
skdskdj:
MsgBox Err.Description
End Sub
Function SalvarTemplate() As Boolean
On Error GoTo sdkjsjk

   If idTemplateSalvo_Selecionado = 0 Then
      frmSalvarTemplate.Show 1
      If Len(Trim(frmSalvarTemplate.cNomeVisao)) > 0 Then
         NomeTemplateSalvo_Selecionado = frmSalvarTemplate.cNomeVisao
      End If
   Else
      idTemplateSalvo_Nome_Selecionado = BI_TemplatesSalvos(idTemplateSalvo_Selecionado).Fields("nome").Value
   End If
   
   If idTemplateSalvo_Selecionado > 0 Or Trim(NomeTemplateSalvo_Selecionado) <> "" Then
        If BI_GravarTemplate(rstTemplate_Atual, txtCampo, rstFiltros_Definidos, idTemplateSalvo_Selecionado, NomeTemplateSalvo_Selecionado) Then
             lblTemplate = NomeTemplateSalvo_Selecionado
             MsgBox "As Definições foram salvas com sucesso", vbInformation
             
        Else
             MsgBox "Não foi possível salvar As definições", vbExclamation
        End If
   End If
   
SalvarTemplate = True
   
Exit Function
sdkjsjk:
MsgBox Err.Description
End Function
Private Sub cmdSelecionar_Click()
On Error GoTo KJKDJSDK
If IsNumeric(dcVisao.BoundText) Then
    If Not AtualizarVisao(idTemplateSalvo_Selecionado) Then
       MsgBox "Não foi possível atualizar a visão", vbExclamation
    Else
       dcVisao.Enabled = False
       cmdSelecionar.Enabled = False
       cmdEditarTemplate.Enabled = False
       Liberar_Bloq_UI True
    End If
Else
    MsgBox "Selecione uma visão de negócio", vbExclamation
End If
Exit Sub
KJKDJSDK:
MsgBox Err.Description
End Sub

Private Sub cmdVisualizar_Click()
On Error GoTo dskdjk
'frameProgresso.Visible = True

Dim nOrdem As Integer

 
AtualizarTreeView_UI rstTemplate_Atual, cTextoGroupBy_Atual, cQueryPrincipal_Atual, False, cQueryTotalizadadoraOpcional_Atual, nOrdem

Exit Sub
dskdjk:
MsgBox Err.Description
End Sub

Private Sub dbgResultado_DragDrop(Source As Control, X As Single, y As Single)
'MsgBox "DragDrop"
End Sub

Private Sub dbgResultado_DragOver(Source As Control, X As Single, y As Single, State As Integer)
'MsgBox "DragOver"
End Sub

Private Sub dbgResultado_HeadClick(ByVal ColIndex As Integer)
On Error GoTo skdjskj

Exit Sub

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgResultado.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        Dim cNomeCampo As String
        Dim cSource As String
        cNomeCampo = dbgResultado.Columns(ColIndex).DataField
        
        Dim clCampoFrom As Collection
        
        Set clCampoFrom = BI_PegarCamposClausulaSelect(rstTmp.Source)
        
        For i = 1 To clCampoFrom.Count
            If InStr(clCampoFrom(i), cNomeCampo) > 0 Then
               cNomeCampo = clCampoFrom(i)
            End If
        Next

        txtCampo = txtCampo & IIf(Len(Trim(txtCampo)) > 0, ",", "") & cNomeCampo
         
     End If
End With


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Public Function AtualizarVisao(idTemplateSalvo As Integer, Optional bExpandirNos As Boolean) As Boolean
On Error GoTo sfkdjskdj

Dim nCodigoTemplate As Integer
nCodigoTemplate = dcVisao.BoundText
If nCodigoTemplate > 0 Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dcVisao.RowSource
   rstTmp.MoveFirst
   rstTmp.Find "ID=" & dcVisao.BoundText
   If Not rstTmp.EOF Then
      Frame1.Enabled = False
      DoEvents
      
      If Not bDataIniciadas Then
         PreparaFiltrosPadrao
         bDataIniciadas = True
      End If
      
      AtualizarCampos_UI idTemplateSalvo, rstTmp, CamposGroupBy_Atual, , clValoresFiltros, "", bExpandirNos
     
      Set rstFiltros_Definidos = BI_IniciarUI_RstFiltro(nCodigoTemplate, CamposGroupBy_Atual, idTemplateSalvo, rstFiltros_Definidos)
      
      Set dbgFiltrosDefinidos.DataSource = rstFiltros_Definidos
      
      BI_AjustarUI_Grid dbgFiltrosDefinidos
            
      Frame1.Enabled = True
   End If
End If

AtualizarVisao = True

Exit Function
sfkdjskdj:
MsgBox Err.Description

End Function


Private Sub dcVisao_Click(Area As Integer)
''MsgBox 1
End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    If Not Inicializar_UI Then
        MsgBox "Não foi possível iniciar a UI", vbExclamation
        Unload Me
    Else
        bFormActive = True
    End If

End If
End Sub

Private Sub Form_Load()

Main

'BI_getDAO.IniciarTransaction

End Sub

Private Sub Form_Unload(Cancel As Integer)
'BI_getDAO.DefazerTransacao
BI_getDAO.FechaConexaoUniversal , True
End

End Sub

Function RederizarTreeView(rstDados As ADODB.Recordset, rstTotais As ADODB.Recordset, Optional bExpandirNos As Boolean) As Boolean
On Error GoTo skdjskk

tvResultado.Nodes.Clear

'tvResultado.Nodes.Add , , "Principal 01", "Principal"

RederizarTreeView = RederizarTreeView_Contruir(tvResultado.Nodes, rstDados, rstTotais, bExpandirNos)

Exit Function
skdjskk:
MsgBox Err.Description
End Function
Function RederizarTreeView_Contruir_NoPrincipal(ndNo As Nodes, fldDados As Fields, fldTotais As Fields, Optional bExpandirNo As Boolean) As Nodes
On Error GoTo skdjskk
Dim cConteudoCampo  As String
cConteudoCampo = ""
For i = 0 To fldDados.Count - fldTotais.Count - 1
    cConteudoCampo = cConteudoCampo & IIf(Len(Trim(cConteudoCampo)) > 0, "\", "") & Left(Replace(UCase(fldDados(i).Name), "(P)", ""), 10)
Next
'cConteudoCampo = Padr(Padr(Trim(Left(cConteudoCampo, 24)), 24, "-"), 5 * (fldDados.Count + 1), "-") & "-> "
cConteudoCampo1 = Padr(Left(Trim(cConteudoCampo), 53), 54, "-")
cConteudoCampo = Padr(cConteudoCampo1, 55 + 5 * ((fldDados.Count - fldTotais.Count) + 1), "-") & "-> "


For i = fldDados.Count - fldTotais.Count To fldDados.Count - 1
    cConteudoCampo = cConteudoCampo & Padl(Replace(UCase(Left(Replace(fldDados(i).Name, "(P)", ""), 8)), "(P)", ""), 12, " ") & IIf(fldDados(i).Name Like "*(P)*", String(9, " "), "")
Next

ndNo.Add , tvwChild, "Principal_0", cConteudoCampo

ndNo("Principal_0").Expanded = True

Set RederizarTreeView_Contruir_NoPrincipal = ndNo

Exit Function
skdjskk:
MsgBox Err.Description
End Function
Function RederizarTreeView_Contruir_TotalPrincipal(ndNo As Nodes, nTotalCamposDados As Integer, rstTotais As ADODB.Recordset, fldDados As Fields) As Nodes
On Error GoTo skdjskk
Dim cConteudoCampo  As String
cConteudoCampo = "TOTAL GERAL"
   
'cConteudoCampo = Padr(Left(cConteudoCampo, 24), 5 * (nTotalCamposDados + 1), "-") & "-> "
cConteudoCampo1 = Padr(Left(Trim(cConteudoCampo), 53), 54, "-")
cConteudoCampo = Padr(cConteudoCampo1, 55 + 5 * ((nTotalCamposDados - rstTotais.Fields.Count) + 1), "-") & "-> "


For i = fldDados.Count - rstTotais.Fields.Count To fldDados.Count - 1
'-For i = 0 To rstTotais.Fields.Count - 1
    cConteudoCampo = cConteudoCampo & Padl(FormatarNumeroPadraoRegional(rstTotais.Fields(Replace(UCase(fldDados(i).Name), "", "")).Value), 12, " ") & IIf(fldDados(i).Name Like "*(P)*", String(9, " "), "")
'Next
Next
ndNo.Add , tvwChild, "Principal_Total", cConteudoCampo

Set RederizarTreeView_Contruir_TotalPrincipal = ndNo

Exit Function
skdjskk:
MsgBox Err.Description
End Function
Function RederizarTreeView_Contruir(ndNo As Nodes, rstDados As ADODB.Recordset, rstTotais As ADODB.Recordset, Optional bExpandirNos As Boolean) As Boolean
On Error GoTo skdjskk

With rstDados
    .MoveFirst
    Dim nPosUltimaOcorrencia As Integer
    Dim cChaveCampo As String
    Dim cChaveCampoAnterior As String
    Dim nKey As Long
    Dim cConteudoCampo As String
    
    'Dim clChavesCampos As New Collection
    
    Set ndNo = RederizarTreeView_Contruir_NoPrincipal(ndNo, rstDados.Fields, rstTotais.Fields, bExpandirNos)
    pbProgresso.Value = 1
    pbProgresso.Max = IIf(.RecordCount = 1, 2, .RecordCount)
    While Not .EOF
        If .RecordCount > 0 Then
           cChaveCampo = ""
           
           lblMensagem = "CONTRUINDO RELATORIO...REGISTRO " & .AbsolutePosition & "/" & .RecordCount
           pbProgresso.Value = .AbsolutePosition
           DoEvents
           For i = 0 To rstDados.Fields.Count - rstTotais.Fields.Count
               If rstDados.Fields(i).Type <> adCurrency Or rstDados.Fields(i).Type = adDecimal Or rstDados.Fields(i).Type = adNumeric Or rstDados.Fields(i).Type = adDouble Then
               cChaveCampoAnterior = ""
               cChaveCampo = cChaveCampo & IIf(Len(Trim(cChaveCampo)) > 0, "!#!", "") & IIf(TratarNulo(rstDados.Fields(i).Name, "") = "", "NULO", TratarNulo(rstDados.Fields(i).Name, "")) & "-" & TratarNulo(rstDados.Fields(i).Value, "0")
                              
               
               nPosUltimaOcorrencia = InStrRev(cChaveCampo, "!#!")
               If nPosUltimaOcorrencia > 0 Then
                  cChaveCampoAnterior = Mid(cChaveCampo, 1, nPosUltimaOcorrencia - 1)
               End If
               
               cConteudoCampo = TratarNulo(rstDados.Fields(i).Value, "NULO")
               
               If Len(Trim(cConteudoCampo)) = 0 Then
                  cConteudoCampo = "NULO"
               End If
               cConteudoCampo1 = Padr(Left(Trim(cConteudoCampo), 53), 54, "-")
               cConteudoCampo = Padr(cConteudoCampo1, 55 + 5 * ((rstDados.Fields.Count - rstTotais.Fields.Count) - i), "-")
               
               If Len(Trim(cChaveCampoAnterior)) > 0 Then
                   If Not No_Existe(ndNo, cChaveCampo) Then
                       ndNo.Add cChaveCampoAnterior, tvwChild, cChaveCampo, cConteudoCampo & "-> " & RetornarValores(rstDados, rstTotais)
                       'ndNo.Item(ndNo.Count - 1).Expanded = bExpandirNos
                   Else
                      ndNo(cChaveCampo).Text = AtualizarDadosNo(ndNo(cChaveCampo).Text, rstDados, rstTotais, rstDados.Fields(i).Name)
                   End If
               Else
                  If Not No_Existe(ndNo, cChaveCampo) Then
                     ndNo.Add "Principal_0", tvwChild, cChaveCampo, cConteudoCampo & "-> " & RetornarValores(rstDados, rstTotais)
                     ndNo.Item(cChaveCampo).Expanded = bExpandirNos
                  Else
                     ndNo(cChaveCampo).Text = AtualizarDadosNo(ndNo(cChaveCampo).Text, rstDados, rstTotais, rstDados.Fields(i).Name)
                  End If
               End If
               End If
           Next
        End If
        .MoveNext
    Wend
End With

lblMensagem = "( " & rstDados.RecordCount & ") REGISTROS PROCESSADOS) - RELATORIO CONCLUIDO COM SUCESSO."
Set ndNo = RederizarTreeView_Contruir_TotalPrincipal(ndNo, rstDados.Fields.Count, rstTotais, rstDados.Fields)
 

RederizarTreeView_Contruir = True

Exit Function
skdjskk:
MsgBox Err.Description
Resume Next
End Function
Function RetornarValores(rstDados As ADODB.Recordset, rstTotais As ADODB.Recordset) As String
On Error GoTo skdjskk
Dim cRetorno As String
Dim nValorAtual As Currency
Dim nTotalCampo As Currency
Dim nPerc As Currency
Dim cValorAtual As String
For i = 0 To rstDados.Fields.Count - 1
    If rstDados.Fields(i).Type = adCurrency Or rstDados.Fields(i).Type = adDecimal Or rstDados.Fields(i).Type = adNumeric Or rstDados.Fields(i).Type = adDouble Then
        nValorAtual = TratarNulo(rstDados.Fields(i).Value, 0)
        cValorAtual = FormatarNumeroPadraoRegional(TratarNulo(rstDados.Fields(i).Value, 0))
        cRetorno = cRetorno & " " & Padl(cValorAtual, 11, " ")
        If UCase(rstDados.Fields(i).Name) Like "*(P)*" Then
           nTotalCampo = CCur(TratarNulo(rstTotais.Fields(Replace(UCase(Replace(rstDados.Fields(i).Name, "", "")), "", "")).Value, "0"))
           If nTotalCampo > 0 Then
              nPerc = Round((nValorAtual / nTotalCampo) * 100, 2)
           Else
              nPerc = 0
           End If
           cRetorno = cRetorno & " (" & CStr(Format(nPerc, "00.00")) & "%)"
        End If
    End If
Next

RetornarValores = cRetorno

Exit Function
skdjskk:
MsgBox Err.Description
Resume Next
 
End Function
Function AtualizarDadosNo(cDadosAtual As String, rstValores As ADODB.Recordset, rstTotais As ADODB.Recordset, cNomeCampoAtual As String) As String
On Error GoTo skdjskk
Dim nPerc As Currency
Dim nNovoValor As Currency
Dim nValorAtual As Currency
Dim cTextoDados As String
Dim nPosSeparador As Integer
Dim cValorAcrescentados As String
Dim clDadosAtual As New Collection
Dim clDadosNovo As New Collection
Dim cTextoPercentual As String

nPosSeparador = InStr(cDadosAtual, "->")
If nPosSeparador > 0 Then
    cTextoDados = Mid(cDadosAtual, nPosSeparador + 3, Len(cDadosAtual) - nPosSeparador + 3)
    
    cTextoDados = LTrim(RTrim(cTextoDados))
    
    cValorAcrescentados = LTrim(RTrim(RetornarValores(rstValores, rstTotais)))
    
    Set clDadosAtual = BI_TransformarListaEmColecao(cTextoDados, " ")
    
    Set clDadosNovo = BI_TransformarListaEmColecao(cValorAcrescentados, " ")
    
    cTextoDados = Mid(cDadosAtual, 1, nPosSeparador + 1) & " "
        
    For i = 1 To clDadosAtual.Count
    
        nValorAtual = CCur(FormatarNumeroPadraoRegional(Trim(clDadosAtual(i))))
        
        nNovoValor = CCur(FormatarNumeroPadraoRegional(Trim(clDadosNovo(i))))
        
        cTextoDados = cTextoDados & " " & Padl(FormatarNumeroPadraoRegional(nNovoValor + nValorAtual), 11, " ")

        If UCase(rstTotais.Fields(i - 1).Name) Like "*(P)*" Then
           nTotalCampo = rstTotais.Fields(i - 1).Value
           nPerc = Round(((nValorAtual + nNovoValor) / nTotalCampo) * 100, 2)
           cTextoPercentual = " (" & LTrim(RTrim(CStr(Format(nPerc, "00.00")))) & "%)"
        Else
           cTextoPercentual = ""
        End If
        
        cTextoDados = cTextoDados & cTextoPercentual
    Next
    
    'cTextoDados = Mid(cDadosAtual, 1, nPosSeparador + 1) & " " & Padl(FormatarNumero(nNovoValor), 15, " ")
    
End If


AtualizarDadosNo = cTextoDados

Exit Function
skdjskk:
MsgBox Err.Description
 
End Function
Function No_Existe(ndNos As Nodes, cKey As String) As Boolean
On Error GoTo skdjskk

Dim nNd As Node

Set nNd = ndNos.Item(cKey)

No_Existe = True

Exit Function
skdjskk:

End Function
Function Filtro_Preparar(cTexto As String) As String
On Error GoTo kfjsdkj
Dim cQuery As String
Dim clValoresCapturados As New Collection

If clValoresFiltros Is Nothing Then
   Set clValoresFiltros = New Collection
    clValoresFiltros.Add (BI_ValorPadrao("DI"))
    clValoresFiltros.Add (BI_ValorPadrao("DF"))
End If

Set clValoresCapturados = Filtro_CapturarValores(cTexto, clValoresFiltros)
 
For i = 1 To clValoresCapturados.Count
    cQuery = cQuery & clValoresCapturados(i)
Next

Filtro_Preparar = cQuery

Exit Function
kfjsdkj:
MsgBox Err.Description
End Function
Function Filtro_CapturarValores(cTexto As String, clValoresAtuais As Collection) As Collection
On Error GoTo kfjsdkj
Dim cValorCampo As String
Dim clRetornoCompleto As New Collection
Dim clRetorno As New Collection
Dim clValores As New Collection
Dim cValor As String
Dim vrValoresCampo As Variant
Dim nIndice As Integer
Set clNomeValoresFiltros = New Collection
maCapturarValoresFiltros.Iniciar "Informe os parametros do Filtro", Me.Top + FrameVisaoResumida.Top, Me.Left + FrameVisaoResumida.Left


Set clValores = BI_TransformarListaEmColecao(cTexto, "?")

For i = 1 To clValores.Count
    cValor = clValores(i)
    If LTrim(RTrim(cValor)) Like "*{*}*" Then
        vrValoresCampo = Split(Replace(Replace(cValor, "{", ""), "}", ""), ";")
        If UBound(vrValoresCampo) > 0 Then
           nIndice = nIndice + 1
           If UCase(LTrim(RTrim(vrValoresCampo(2)))) = "D" Then
              maCapturarValoresFiltros.AddCampo LTrim(RTrim(CStr(vrValoresCampo(1)))), "99/99/99", "dd/mm/yy", Format(clValoresAtuais(nIndice), "dd/mm/yy"), eData
               clNomeValoresFiltros.Add LTrim(RTrim(CStr(vrValoresCampo(1))))
           End If
        Else
            If UCase(LTrim(RTrim(cValor))) = "\N" Then
               maCapturarValoresFiltros.AddNovaLinha
            End If
        End If
    End If
Next
Set clRetorno = maCapturarValoresFiltros.Exibir
nIndice = 0
If clRetorno.Count > 0 Then
    Set clValoresAtuais = clRetorno
    For i = 1 To clValores.Count
        If UCase(LTrim(RTrim(clValores(i)))) Like "{*}" Then
           nIndice = nIndice + 1
           vrValoresCampo = Split(clValores(i), ";")
           cValorCampo = clRetorno(nIndice)
           If UBound(vrValoresCampo) > 0 Then
               If UCase(LTrim(RTrim(vrValoresCampo(2)))) = "D" Then
                   cValorCampo = Format(clRetorno(nIndice), "mm/dd/yy")
               End If
           End If
           clRetornoCompleto.Add cValorCampo
        Else
           clRetornoCompleto.Add clValores(i)
        End If
    Next
End If

Set Filtro_CapturarValores = clRetornoCompleto

Exit Function
kfjsdkj:
MsgBox Err.Description
Resume Next
End Function

Function AtualizarCampos_UI(idTemplateSalvo As Integer, rstTemplate As ADODB.Recordset, cTextoGroupBy As String, Optional cFiltros As String, Optional clValoresPadroesFiltro As Collection, Optional cFiltrosAdicionais As String, Optional bExpandirNos As Boolean) As Boolean
On Error GoTo skdjsdkj
Dim cQueryPrincipal As String
Dim cQueryPrincipalTop0 As String
Dim cQueryTotalizadadoraOpcional As String
Dim cClausulaWHERE As String
Dim clRetornoFiltro As New Collection

Set clNomeValoresFiltros = New Collection


If Len(Trim(cTextoGroupBy)) = 0 Then
   If idTemplateSalvo > 0 Then
      Dim rstTemplateSalvo As New ADODB.Recordset
      Set rstTemplateSalvo = BI_TemplatesSalvos(idTemplateSalvo)
      If rstTemplateSalvo.RecordCount > 0 Then
         cTextoGroupBy = TratarNulo(rstTemplateSalvo.Fields("Dimensoes").Value, "")
      End If
   Else
      cTextoGroupBy = TratarNulo(rstTemplate.Fields("CamposGroupBy").Value, "")
   End If
End If
txtCampo = BI_PrepararCampoGroupBy(cTextoGroupBy)

cQueryPrincipal = TratarNulo(rstTemplate.Fields("QueryPrincipal").Value, "")
  
cQueryTotalizadadoraOpcional = TratarNulo(rstTemplate.Fields("QueryTotalizadoraOpcional").Value, "")

Set clRetornoFiltro = BI_PreencherClausulaWHERE_ValoresPadrao(TratarNulo(rstTemplate.Fields("filtros").Value, ""), clValoresPadroesFiltro)

If clRetornoFiltro.Count > 0 Then
    cClausulaWHERE = IIf(Len(Trim(cFiltros)) = 0, clRetornoFiltro(1), cFiltros)
    filtros = clRetornoFiltro(2)
    If Len(Trim(cFiltros)) = 0 And clValoresPadroesFiltro Is Nothing Then
         Set clValoresFiltros = clRetornoFiltro(3)
    End If
    
    Set clNomeValoresFiltros = clRetornoFiltro(4)
End If
txtFiltroPadrao = ""

For i = 1 To clNomeValoresFiltros.Count
    txtFiltroPadrao = txtFiltroPadrao & clNomeValoresFiltros(i) & " " & clValoresFiltros(i) & " "
Next

If Len(Trim(cClausulaWHERE)) > 0 Then
   cQueryPrincipal = Replace(cQueryPrincipal, "where", "where " & cClausulaWHERE)
End If

If Len(Trim(cFiltrosAdicionais)) > 0 Then
   Dim vrFiltrosAdicionais As Variant
   Dim cQueryFiltroAdicional As String
   Dim cNomeCampoFiltroAdicional As String
   vrFiltrosAdicionais = Split(cFiltrosAdicionais, "=")
   cNomeCampoFiltroAdicional = BI_PegarNomeCompletoCampo(cQueryPrincipal, CStr(vrFiltrosAdicionais(0)))
   cNomeCampoFiltroAdicional = LTrim(RTrim(Mid(cNomeCampoFiltroAdicional, 1, InStr(cNomeCampoFiltroAdicional, " "))))
   cQueryFiltroAdicional = cNomeCampoFiltroAdicional & IIf(Len(Trim(vrFiltrosAdicionais(1))) > 20, " like '" & vrFiltrosAdicionais(1) & "%'", " ='" & vrFiltrosAdicionais(1) & "'")
   cFiltroAdicionalEscolhido = cQueryFiltroAdicional
   cQueryPrincipal = Replace(cQueryPrincipal, "where", "where " & cQueryFiltroAdicional & " and ")
End If

cQueryPrincipalTop0 = Replace(UCase(cQueryPrincipal), "SELECT ", "SELECT TOP 0 ")

If Not IIf(IsNull(rstTemplate.Fields("SumarizarAutomaticamente").Value), False, rstTemplate.Fields("SumarizarAutomaticamente").Value) Then
    If Len(Trim(cQueryTotalizadadoraOpcional)) > 0 Then
       cQueryTotalizadadoraOpcional = Replace(cQueryTotalizadadoraOpcional, "[P]", cClausulaWHERE & IIf(Len(Trim(cQueryFiltroAdicional)) > 0, " and " & cQueryFiltroAdicional, ""))
    End If
End If

If cQueryPrincipal <> "" Then
   
   lblMensagem = "PREPARANDO TEMPLATE..."
   Dim rstTmpTop0 As New ADODB.Recordset
   
   Set rstTmpTop0 = BI_getDAO.GerarResultSet(cQueryPrincipalTop0)
   Set rstVisao = rstTmpTop0
   Set rstTemplate_Atual = rstTemplate
   cTextoGroupBy_Atual = cTextoGroupBy
   cQueryPrincipal_Atual = cQueryPrincipal
   cQueryTotalizadadoraOpcional_Atual = cQueryTotalizadadoraOpcional
   
End If

AtualizarCampos_UI = True

Exit Function
skdjsdkj:
MsgBox Err.Description
 Resume Next
End Function



Function Inicializar_UI() As Boolean
On Error GoTo skdjsdkj

If Not Inicializar_UI_DCVisao() Then Exit Function

Liberar_Bloq_UI False

Inicializar_UI = True

Exit Function
skdjsdkj:
MsgBox Err.Description
End Function

Function Inicializar_UI_DCVisao() As Boolean
On Error GoTo skdjsdkj

Set dcVisao.RowSource = BI_getDAO.Gerar_ResultSet_Editaval("select * from BI_Template", adOpenStatic, adLockBatchOptimistic)
dcVisao.BoundColumn = "ID"
dcVisao.ListField = "NomeTemplate"

 Inicializar_UI_DCVisao = True

Exit Function
skdjsdkj:
MsgBox Err.Description
End Function


Function PegarCodigoTemplateAtual() As Integer
On Error GoTo skdjskj

Dim nCodigoTemplate As Integer

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dcVisao.RowSource
If rstTmp.AbsolutePosition > 0 Then
   'Dim nCodigoTemplate As Integer
   nCodigoTemplate = rstTmp.Fields("id").Value
End If

PegarCodigoTemplateAtual = nCodigoTemplate

Exit Function
skdjskj:
MsgBox Err.Description
End Function

 
Function BI_PrepararFiltroAdicional() As Boolean
On Error GoTo skdjskj
If Not tvResultado.SelectedItem Is Nothing And Len(Trim(cFiltroAdicionalEscolhido)) = 0 Then
    Dim cCampoSelecionado As String
    Dim cValorSelecionado As String
    Dim nIndiceCampo As Integer
    Dim vrNomeCampos As Variant
    Dim vrDadosLinha As Variant
    
    vrDadosLinha = Split(tvResultado.SelectedItem.FullPath, "!#!")
    
    nIndiceCampo = UBound(vrDadosLinha)
    
    If nIndiceCampo > 0 Then
        cValorSelecionado = RTrim(LTrim(Mid(vrDadosLinha(nIndiceCampo), 1, InStr(vrDadosLinha(nIndiceCampo), "--") - 1)))
        
        vrNomeCampos = Split(txtCampo, ",")
        
        cCampoSelecionado = vrNomeCampos(nIndiceCampo - 1)
        
        txtFiltroAdicional = cCampoSelecionado
        txtValorCampoFiltroAdicional = cValorSelecionado
    End If

End If
BI_PrepararFiltroAdicional = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Private Sub Frame2_DragDrop(Source As Control, X As Single, y As Single)

End Sub

Private Sub tvResultado_Click()
BI_PrepararFiltroAdicional
End Sub


Private Sub tvResultado_KeyUp(KeyCode As Integer, Shift As Integer)
BI_PrepararFiltroAdicional
End Sub



Function Liberar_Bloq_UI(status As Boolean)
On Error GoTo SKDJSK

cmdVisualizar.Enabled = status
cmdSalvaVisao.Enabled = status
cmdFecharVisao.Enabled = status
cmdAlterarCampos.Enabled = status
cmdAlterarFiltro.Enabled = status
cmdFiltroAdicional.Enabled = status
'cmdLimparfiltro.Enabled = status
cmdExpandir.Enabled = status
cmdRelatorio.Enabled = status
'cmdEditarTemplate.Enabled = status


Exit Function
SKDJSK:
MsgBox Err.Description
End Function

