VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmCatalogo 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Catálogos"
   ClientHeight    =   4860
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11535
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4860
   ScaleWidth      =   11535
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   1005
      Left            =   45
      TabIndex        =   2
      Top             =   3720
      Width           =   11415
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Itens"
         Height          =   765
         Left            =   6243
         Picture         =   "frmCatalogo.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   765
         Index           =   3
         Left            =   8169
         Picture         =   "frmCatalogo.frx":028F
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar"
         Height          =   765
         Left            =   10095
         Picture         =   "frmCatalogo.frx":0F23
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   4317
         Picture         =   "frmCatalogo.frx":1B25
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Editar"
         Height          =   765
         Left            =   2400
         Picture         =   "frmCatalogo.frx":279B
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Novo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   465
         Picture         =   "frmCatalogo.frx":320F
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   840
         Left            =   15
         TabIndex        =   8
         Top             =   135
         Width           =   11370
      End
   End
   Begin MSDataGridLib.DataGrid dbgCatalogosDisponiveis 
      Height          =   3060
      Left            =   195
      TabIndex        =   0
      Top             =   450
      Width           =   11010
      _ExtentX        =   19420
      _ExtentY        =   5398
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
         DataField       =   "clientenome"
         Caption         =   "Cliente"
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
         DataField       =   "catalogonome"
         Caption         =   "Catalogo"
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
         DataField       =   "vendedornome"
         Caption         =   "Vendedor Resp."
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
         DataField       =   "id"
         Caption         =   "Id Catalogo"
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
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2475,213
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2894,74
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   975,118
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Caption         =   "Catálogos disponíveis"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3555
      Left            =   45
      TabIndex        =   1
      Top             =   105
      Width           =   11400
   End
End
Attribute VB_Name = "frmCatalogo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public dDAoCat As New DAO_DinnamuS.conexao

Private bFormActive  As Boolean

Private Sub cmdAdd_Click()
On Error GoTo sdkjdsk

bFormActive = True
frmCatalogoAdd.idCatalogo = 0
frmCatalogoAdd.Show 1

 Exit Sub
sdkjdsk:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo sdkjdsk

bFormActive = True
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCatalogosDisponiveis.DataSource
If rstTmp.AbsolutePosition > 0 Then
    If MsgBox("Confirma a exclusão catalogo?", vbQuestion + vbYesNo) = vbYes Then
       dDAoCat.ExecutaSQL "delete from catalogo where id=" & rstTmp.Fields("id").Value
       iniciarUI_dbg
    End If
End If

Exit Sub
sdkjdsk:
MsgBox Err.Description

End Sub

Private Sub cmdImprimir_Click(Index As Integer)
On Error GoTo sdkjdsk

bFormActive = True
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCatalogosDisponiveis.DataSource
If rstTmp.AbsolutePosition > 0 Then
    frmCatalogoImprimir.idCatalogo = rstTmp.Fields("id").Value
    frmCatalogoImprimir.Show 1
End If

Exit Sub
sdkjdsk:
MsgBox Err.Description

End Sub

Private Sub cmdUpdate_Click()
On Error GoTo sdkjdsk

bFormActive = True
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCatalogosDisponiveis.DataSource
If rstTmp.AbsolutePosition > 0 Then
    frmCatalogoAdd.idCatalogo = rstTmp.Fields("id").Value
    frmCatalogoAdd.Show 1
    
End If

Exit Sub
sdkjdsk:
MsgBox Err.Description

End Sub

Private Sub Command1_Click(Index As Integer)

End Sub

Private Sub Command2_Click()
On Error GoTo sdkjdsk

bFormActive = True
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCatalogosDisponiveis.DataSource
If rstTmp.AbsolutePosition > 0 Then
    Set frmCatalogoItens.dDaoDinnamus = dDAoCat
    frmCatalogoItens.idCatalogo = rstTmp.Fields("id").Value
    frmCatalogoItens.Show 1
    
End If

Exit Sub
sdkjdsk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
On Error GoTo kdjskjdks

If bFormActive Then
    Exit Sub
Else
    bFormActive = True
End If

nRet = VerificaAcesso("CAT_PRO")
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
End If


 dDAoCat.AbrirConexaoUniversal True

If Not iniciarUI Then
    MsgBox "Não foi possível inicializar UI", vbInformation
End If


Exit Sub

kdjskjdks:
MsgBox Err.Description
End Sub

Public Function iniciarUI_dbg() As Boolean
On Error GoTo jdkfjdk

Dim cSQL As String

cSQL = "SELECT     CLIENTES.nome AS clientenome, catalogo.descricao AS catalogonome, vendedor.nome AS vendedornome, catalogo.id " & _
"FROM         catalogo INNER JOIN " & _
                      "CLIENTES ON catalogo.clientesidunico = CLIENTES.idunico INNER JOIN " & _
                      "vendedor ON catalogo.vendedorchaveunica = vendedor.CHAVEUNICA order by clientes.nome"


Dim Linha As Integer
Linha = dbgCatalogosDisponiveis.Row
Dim rstTmp As ADODB.Recordset

Set rstTmp = dDAoCat.GerarResultSet(cSQL)
Set dbgCatalogosDisponiveis.DataSource = rstTmp

If Linha >= 0 Then
 If rstTmp.RecordCount <= Linha Then
    dbgCatalogosDisponiveis.Row = rstTmp.RecordCount - 1
 Else
   dbgCatalogosDisponiveis.Row = Linha
 End If
End If


iniciarUI_dbg = True

Exit Function
jdkfjdk:
MsgBox Err.Description

End Function
Private Function iniciarUI() As Boolean
On Error GoTo jdkfjdk

If Not iniciarUI_dbg Then
   MsgBox "Não foi possível carregar o grid", vbExclamation
   Exit Function
End If

iniciarUI = True

Exit Function
jdkfjdk:
MsgBox Err.Description

End Function

Private Sub Form_Unload(Cancel As Integer)
dDAoCat.FechaConexaoUniversal , True
End Sub

