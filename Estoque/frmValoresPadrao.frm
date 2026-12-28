VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmValoresPadrao 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Valores Padrão"
   ClientHeight    =   7995
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13665
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   13665
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00C0FFFF&
      ForeColor       =   &H00C0FFFF&
      Height          =   5880
      Left            =   0
      TabIndex        =   4
      Top             =   1215
      Width           =   13680
      Begin MSDataGridLib.DataGrid dbgValoresPadrao 
         Height          =   5490
         Left            =   105
         TabIndex        =   5
         Top             =   210
         Width           =   13440
         _ExtentX        =   23707
         _ExtentY        =   9684
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   24
         FormatLocked    =   -1  'True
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "descricao"
            Caption         =   "Campo"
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
            DataField       =   "valor"
            Caption         =   "Valor"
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
            DataField       =   "ativo"
            Caption         =   "Usar campo?"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "SIM"
               FalseValue      =   "não"
               NullValue       =   "não"
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            BeginProperty Column00 
               Locked          =   -1  'True
               ColumnWidth     =   4875,024
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   6134,74
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1739,906
            EndProperty
         EndProperty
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
      Height          =   615
      Left            =   7920
      TabIndex        =   2
      Top             =   7215
      Width           =   1560
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Editar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4425
      TabIndex        =   1
      Top             =   7200
      Width           =   1560
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   $"frmValoresPadrao.frx":0000
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   840
      Left            =   0
      TabIndex        =   6
      Top             =   495
      Width           =   13695
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LISTAGEM DE VALORES PADRÃO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   -15
      TabIndex        =   3
      Top             =   -15
      Width           =   13725
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Height          =   915
      Left            =   -30
      TabIndex        =   0
      Top             =   7065
      Width           =   13710
   End
End
Attribute VB_Name = "frmValoresPadrao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private rstTmpDadosUsuario As ADODB.Recordset
Public ValorPadraoNome As String
Public ValorPadraoUsuario As Long
Private JaCarregou As Boolean

Private Sub cmdFechar_Click()
JaCarregou = False
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo sjkdkjk

Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgValoresPadrao.DataSource

If rstTmp.RecordCount > 0 Then
   
    Dim posicao As Integer
    posicao = rstTmp.AbsolutePosition
    
    rstTmpDadosUsuario.MoveFirst
    rstTmpDadosUsuario.Move posicao - 1
    
    
    If rstTmpDadosUsuario("ui_componente_tipo").Value = "dbcombo" Then
       AbrirFormCombo rstTmpDadosUsuario
    ElseIf rstTmpDadosUsuario("ui_componente_tipo").Value = "checkbox" Then
        AbrirFormCheckbox rstTmpDadosUsuario
    ElseIf rstTmpDadosUsuario("ui_componente_tipo").Value = "textfield" Then
            AbrirFormTextField rstTmpDadosUsuario
    End If
       
    Set rstTmp = IniciarGrid()
    rstTmp.AbsolutePosition = posicao
    Set dbgValoresPadrao.DataSource = rstTmp
   
End If


Exit Sub
sjkdkjk:
MsgBox Err.Description
End Sub
Private Sub AbrirFormTextField(rstTmp As ADODB.Recordset)
On Error GoTo skjdksjk
      
      Set frmValorPadraoEditarTextfield.rstDadosValorPadrao = rstTmp
      frmValorPadraoEditarTextfield.nomeValorPadrao = ValorPadraoNome
      frmValorPadraoEditarTextfield.usuario = ValorPadraoUsuario
      frmValorPadraoEditarTextfield.Show 1
      
Exit Sub
skjdksjk:
MsgBox Err.Description

End Sub


Private Sub AbrirFormCheckbox(rstTmp As ADODB.Recordset)
On Error GoTo skjdksjk
      
      Set frmValorPadraoEditarBoolean.rstDadosValorPadrao = rstTmp
      frmValorPadraoEditarBoolean.nomeValorPadrao = ValorPadraoNome
      frmValorPadraoEditarBoolean.usuario = ValorPadraoUsuario
      frmValorPadraoEditarBoolean.Show 1
      
Exit Sub
skjdksjk:
MsgBox Err.Description

End Sub

Private Sub AbrirFormCombo(rstTmp As ADODB.Recordset)
On Error GoTo skjdksjk
      
      Set frmValorPadraoEditarDbcombo.rstDadosValorPadrao = rstTmp
      frmValorPadraoEditarDbcombo.nomeValorPadrao = ValorPadraoNome
      frmValorPadraoEditarDbcombo.usuario = ValorPadraoUsuario
      frmValorPadraoEditarDbcombo.Show 1
      
Exit Sub
skjdksjk:
MsgBox Err.Description

End Sub

Private Sub dbgValoresPadrao_GotFocus()
KeyPreview = False
End Sub

Private Sub dbgValoresPadrao_KeyPress(KeyAscii As Integer)
On Error GoTo skdskdjk

If KeyAscii = 13 Then
    cmdGravar_Click
End If

Exit Sub
skdskdjk:
MsgBox Err.Description
End Sub


Private Sub dbgValoresPadrao_LostFocus()
KeyPreview = True
End Sub

Private Sub Form_Activate()
If Not JaCarregou Then If Not IniciarUI() Then Unload Me
End Sub

Function IniciarGrid() As ADODB.Recordset

Set rstTmpDadosUsuario = lista_cadastro_valor_padrao_detalhe_usuario_2(ValorPadraoNome, ValorPadraoUsuario)

Set IniciarGrid = lista_cadastro_valor_padrao_detalhe_usuario_2_valor_final(rstTmpDadosUsuario, ValorPadraoNome, ValorPadraoUsuario)


End Function
Function IniciarUI() As Boolean
On Error GoTo skdjsjkd
Dim rstTmpValorPadrao As ADODB.Recordset
Dim rstTmpValorPadraoUsuario As ADODB.Recordset

Set rstTmpValorPadraoUsuario = IniciarGrid()
If rstTmpValorPadraoUsuario.RecordCount = 0 Then
   MsgBox "Não existem valores padrão definidos." & vbCrLf & vbCrLf & " DEFINA O CADASTRO PADRÃO NO BOTÃO AO LADO", vbExclamation
   Unload Me
End If

Set rstTmpValorPadrao = lista_cadastro_valor_padrao(ValorPadraoNome)


Set dbgValoresPadrao.DataSource = rstTmpValorPadraoUsuario


If rstTmpValorPadrao.RecordCount > 0 Then
   txtNomeModulo = rstTmpValorPadrao.Fields("descricao").Value
End If

dbgValoresPadrao.SetFocus

JaCarregou = True
IniciarUI = True
Exit Function
skdjsjkd:
MsgBox Err.Description

End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then Unload Me
End Sub

Private Sub Form_Load()
JaCarregou = False
End Sub
