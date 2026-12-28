VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmCadastroProdutoBasico 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro Produto Basico"
   ClientHeight    =   7155
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10815
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7155
   ScaleWidth      =   10815
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Filtrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   105
      TabIndex        =   18
      Top             =   15
      Width           =   10275
      Begin VB.CommandButton cmdLimpar 
         Caption         =   "Limpar Filtro"
         Height          =   375
         Left            =   8835
         TabIndex        =   23
         Top             =   255
         Width           =   1350
      End
      Begin VB.TextBox txtPesquisarCodbarra 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7230
         TabIndex        =   22
         Top             =   270
         Width           =   1590
      End
      Begin VB.TextBox txtPesquisarReferencia 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5625
         TabIndex        =   21
         Top             =   270
         Width           =   1590
      End
      Begin VB.TextBox txtPesquisarNome 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1320
         TabIndex        =   20
         Top             =   270
         Width           =   4290
      End
      Begin VB.TextBox txtPesquisarCodigo 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   285
         TabIndex        =   19
         Top             =   270
         Width           =   1020
      End
   End
   Begin VB.Frame fraProduto 
      Caption         =   "DADOS DO PRODUTO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2640
      Left            =   105
      TabIndex        =   10
      Top             =   3240
      Width           =   10665
      Begin VB.TextBox txtNome 
         Appearance      =   0  'Flat
         DataField       =   "nome"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   2175
         TabIndex        =   1
         Top             =   885
         Width           =   8400
      End
      Begin VB.TextBox txtCodigo 
         Appearance      =   0  'Flat
         DataField       =   "codigo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   2190
         TabIndex        =   0
         Top             =   390
         Width           =   1725
      End
      Begin VB.TextBox txtReferencia 
         Appearance      =   0  'Flat
         DataField       =   "referencia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   2145
         TabIndex        =   2
         Top             =   1410
         Width           =   2520
      End
      Begin VB.TextBox txtCodBarraForn 
         Appearance      =   0  'Flat
         DataField       =   "codbarraforn"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   7035
         TabIndex        =   3
         Top             =   1410
         Width           =   3540
      End
      Begin MSDataListLib.DataCombo dcTabela 
         Height          =   420
         Left            =   7905
         TabIndex        =   11
         Top             =   360
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   741
         _Version        =   393216
         BackColor       =   12648447
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox mskPreco 
         DataField       =   "precovenda"
         Height          =   420
         Left            =   2145
         TabIndex        =   4
         Top             =   1935
         Width           =   2520
         _ExtentX        =   4445
         _ExtentY        =   741
         _Version        =   393216
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CODIGO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   90
         TabIndex        =   17
         Top             =   390
         Width           =   2040
      End
      Begin VB.Label Label2 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "NOME"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   90
         TabIndex        =   16
         Top             =   885
         Width           =   2040
      End
      Begin VB.Label Label3 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "REFERENCIA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   90
         TabIndex        =   15
         Top             =   1410
         Width           =   2040
      End
      Begin VB.Label Label4 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "C.BARRA FORN"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   4710
         TabIndex        =   14
         Top             =   1410
         Width           =   2295
      End
      Begin VB.Label Label5 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "P.VENDA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   75
         TabIndex        =   13
         Top             =   1905
         Width           =   2040
      End
      Begin VB.Label Label7 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "TAB.PRECO PADRÃO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   4575
         TabIndex        =   12
         Top             =   375
         Width           =   3285
      End
   End
   Begin VB.CommandButton cmdNovo 
      Caption         =   "&Novo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   360
      TabIndex        =   5
      Top             =   6105
      Width           =   2820
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   7635
      TabIndex        =   7
      Top             =   6105
      Width           =   2820
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Editar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   4020
      TabIndex        =   6
      Top             =   6105
      Width           =   2820
   End
   Begin MSDataGridLib.DataGrid dbgProdutos 
      Height          =   2295
      Left            =   120
      TabIndex        =   8
      Top             =   855
      Width           =   10605
      _ExtentX        =   18706
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   5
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
         DataField       =   "nome"
         Caption         =   "Nome"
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
         DataField       =   "referencia"
         Caption         =   "Referencia"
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
         DataField       =   "codbarraforn"
         Caption         =   "Cod Barra"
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
      BeginProperty Column04 
         DataField       =   "precovenda"
         Caption         =   "Preco Venda"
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
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4364,788
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1574,929
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1725,165
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1319,811
         EndProperty
      EndProperty
   End
   Begin VB.Label Label6 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1110
      Left            =   90
      TabIndex        =   9
      Top             =   5940
      Width           =   10665
   End
End
Attribute VB_Name = "frmCadastroProdutoBasico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bNovo As Boolean
Private bForm As Boolean
Private dDaoProdBasico As New DAO_DinnamuS.conexao

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo skdjskj

If cmdGravar.Caption = "&CANCELAR" Then
    
    Bloquear_Desbloquear_Campos Me, False, "fraProduto"
    cmdGravar.Caption = "&EDITAR"
    cmdNovo.Caption = "&NOVO"
    dbgProdutos.Enabled = True
    Dim rst As New ADODB.Recordset
    Set rst = dbgProdutos.DataSource
    If bNovo Then
        bNovo = False
        SetarDataSourceCampos Me, rst, ""
    Else
        rst.CancelBatch adAffectAllChapters
        rst.MoveNext
        rst.MovePrevious
    End If
    cmdGravar.SetFocus
Else

    Bloquear_Desbloquear_Campos Me, True, "fraProduto"
    cmdGravar.Caption = "&CANCELAR"
    cmdNovo.Caption = "&GRAVAR"
    dbgProdutos.Enabled = False
    txtNome.SetFocus
End If

Exit Sub

skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdLimpar_Click()
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgProdutos.DataSource
    rstTmp.Filter = adFilterNone
    
    Set dbgProdutos.DataSource = rstTmp
    txtPesquisarCodbarra = ""
    txtPesquisarCodigo = ""
    txtPesquisarReferencia = ""
    txtPesquisarNome = ""
    
End Sub

Private Sub cmdNovo_Click()
On Error GoTo skdjskj
Dim rst As New ADODB.Recordset
If cmdNovo.Caption = "&GRAVAR" Then

  If Len(Trim(txtNome)) = 0 Then
            MsgBox "DIGITE O NOME DO PRODUTO"
            Exit Sub
        End If
        
        If Not IsNumeric(mskPreco) Then
            MsgBox "DIGITE 0 PRECO DO PRODUTO"
            Exit Sub
        End If
               
    
    If Not ValidarNome(txtNome, txtCodigo) Then Exit Sub
       
    
    If Len(Trim(txtReferencia)) > 0 Then
        If Not ValidarReferencia(txtReferencia, txtCodigo) Then Exit Sub
    End If
    If Len(Trim(txtCodBarraForn)) > 0 Then
        If Not ValidarBarraForn(txtCodBarraForn, txtCodigo) Then Exit Sub
    End If
    Bloquear_Desbloquear_Campos Me, False, "fraProduto"
    cmdGravar.Caption = "&EDITAR"
    cmdNovo.Caption = "&NOVO"
    dbgProdutos.Enabled = True
    If bNovo Then
        bNovo = False
        
      
        If IniciarProduto(txtNome, txtReferencia, txtCodBarraForn, mskPreco, Form1.lojaAtual.Recordset!codigo, CInt(dcTabela.BoundText)) Then
            IniciarUI_DbgProd 0
            Set rst = dbgProdutos.DataSource
            If rst.RecordCount > 0 Then
               rst.MoveLast
            End If
            MsgBox "Produto incluido com sucesso", vbInformation
        Else
            MsgBox "Não foi possível incluir o Produto ", vbInformation
        End If
        
    Else
        Set rst = dbgProdutos.DataSource
        rst.UpdateBatch adAffectAllChapters
        rst.MoveNext
        rst.MovePrevious
        cmdGravar.SetFocus
    End If
    
Else
    bNovo = True
    Bloquear_Desbloquear_Campos Me, False, "fraProduto"
    cmdGravar.Caption = "&CANCELAR"
    cmdNovo.Caption = "&GRAVAR"
    dbgProdutos.Enabled = True

    Bloquear_Desbloquear_Campos Me, True, "fraProduto"
    
    ReSetarDataSourceCampos Me, "fraProduto"
    
    LimparCampos Me, "fraProduto"
     
    txtNome.SetFocus
End If

Exit Sub

skdjskj:
MsgBox Err.Description

End Sub

Private Sub dcTabela_Change()
If bForm Then
  If IsNumeric(dcTabela.BoundText) Then
      IniciarUI_DbgProd CInt(dcTabela.BoundText)
  End If
End If
End Sub

Private Sub Form_Activate()
If Not bForm Then
    
    If Not IniciarUI Then Unload Me
    
    bForm = True
End If

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_Load()
dDaoProdBasico.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoProdBasico.FechaConexaoUniversal False, True
bForm = False
End Sub


Function IniciarUI() As Boolean
On Error GoTo skdjskjd

If Not IniciarUI_DCTabela Then Exit Function

If Not IniciarUI_DbgProd(0) Then Exit Function

Bloquear_Desbloquear_Campos Me, False, "fraProduto"



IniciarUI = True

Exit Function
skdjskjd:
MsgBox Err.Description
End Function
Public Function SetarDataSourceCampos(frm_me As Form, rstTmp As ADODB.Recordset, Optional cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    
    If Len(Trim(cContainer)) = 0 Or controle.Container.Name = cContainer Then
    If TypeOf controle Is TextBox Then
        If controle.Name Like "txt*" Then
           'Debug.Print controle.Name
           Set controle.DataSource = rstTmp
        End If
    ElseIf TypeOf controle Is DTPicker Then
           If controle.Name Like "dt*" Then
            'Debug.Print controle.Name
             
             'Set controle.DataSource = rstTmp
           End If
    ElseIf TypeOf controle Is MaskEdBox Then
            If controle.Name Like "msk*" Or controle.Name Like "dt*" Then
                Set controle.DataSource = rstTmp
            End If
    ElseIf TypeOf controle Is ComboBox Or TypeOf controle Is DataCombo Then
           If controle.Name Like "cb*" Then
              Set controle.DataSource = rstTmp
           End If
    ElseIf TypeOf controle Is CheckBox Then
           If controle.Name Like "chk*" Then
              Set controle.DataSource = rstTmp
           End If
    ElseIf TypeOf controle Is Image Then
           If controle.Name Like "img*" Then
              Set controle.DataSource = rstTmp
           End If
    End If
    End If
Next

SetarDataSourceCampos = True

Exit Function
kjskdjsk:
MsgBox Err.Description & "-SetarDataSourceCampos"


End Function

Public Function ReSetarDataSourceCampos(frm_me As Form, Optional cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    
    If Len(Trim(cContainer)) = 0 Or controle.Container.Name = cContainer Then
    If TypeOf controle Is TextBox Then
        If controle.Name Like "txt*" Then
           'Debug.Print controle.Name
           Set controle.DataSource = Nothing
        End If
    ElseIf TypeOf controle Is DTPicker Then
           If controle.Name Like "dt*" Then
            'Debug.Print controle.Name
             
             'Set controle.DataSource = rstTmp
           End If
    ElseIf TypeOf controle Is MaskEdBox Then
            If controle.Name Like "msk*" Or controle.Name Like "dt*" Then
                Set controle.DataSource = Nothing
            End If
    ElseIf TypeOf controle Is ComboBox Or TypeOf controle Is DataCombo Then
           If controle.Name Like "cb*" Then
              Set controle.DataSource = Nothing
           End If
    ElseIf TypeOf controle Is CheckBox Then
           If controle.Name Like "chk*" Then
              Set controle.DataSource = Nothing
           End If
    ElseIf TypeOf controle Is Image Then
           If controle.Name Like "img*" Then
              Set controle.DataSource = Nothing
           End If
    End If
    End If
Next

ReSetarDataSourceCampos = True

Exit Function
kjskdjsk:
MsgBox Err.Description & "-SetarDataSourceCampos"

End Function
Public Function LimparCampos(frm_me As Form, Optional cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    
    If Len(Trim(cContainer)) = 0 Or controle.Container.Name = cContainer Then
    If TypeOf controle Is TextBox Then
        If controle.Name Like "txt*" Then
           'Debug.Print controle.Name
            controle.Text = ""
        End If
    ElseIf TypeOf controle Is MaskEdBox Then
            If controle.Name Like "msk*" Or controle.Name Like "dt*" Then
                 controle.Text = ""
            End If
    ElseIf TypeOf controle Is ComboBox Or TypeOf controle Is DataCombo Then
           If controle.Name Like "cb*" Then
               controle = ""
           End If
     
    End If
    End If
Next

LimparCampos = True

Exit Function
kjskdjsk:
MsgBox Err.Description & "-SetarDataSourceCampos"

End Function

Public Function Bloquear_Desbloquear_Campos(frm_me As Form, status As Boolean, Optional cContainer As String) As Boolean
On Error GoTo kjskdjsk
Dim controle As Control

For i = 0 To frm_me.Controls.Count - 1
    Set controle = frm_me.Controls(i)
    
    If Len(Trim(cContainer)) = 0 Or controle.Container.Name = cContainer Then
    
        If TypeOf controle Is TextBox Then
            If controle.Name Like "txt*" Then
               'Debug.Print controle.Name
               controle.Enabled = status
            End If
        ElseIf TypeOf controle Is DTPicker Then
               If controle.Name Like "dt*" Then
                controle.Enabled = status
               End If
        ElseIf TypeOf controle Is MaskEdBox Then
                If controle.Name Like "msk*" Or controle.Name Like "dt*" Then
                    controle.Enabled = status
                End If
        ElseIf TypeOf controle Is ComboBox Or TypeOf controle Is DataCombo Then
               If controle.Name Like "cb*" Then
                 controle.Enabled = status
               End If
        ElseIf TypeOf controle Is CheckBox Then
               If controle.Name Like "chk*" Then
                  controle.Enabled = status
               End If
        ElseIf TypeOf controle Is Image Then
               If controle.Name Like "img*" Then
                  controle.Enabled = status
               End If
        End If
        
        
    End If
Next

Bloquear_Desbloquear_Campos = True

Exit Function
kjskdjsk:
MsgBox Err.Description & "-Bloquear_Desbloquear_Campos"
Resume Next
End Function


Function IniciarUI_DbgProd(nTabela As Integer) As Boolean
On Error GoTo skdjskjd

If nTabela = 0 Then
    nTabela = RetornaCodigoTabelaDePreco(dDaoProdBasico.GetObjetoConexao)
End If
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoProdBasico.Gerar_ResultSet_Editaval("select ig.chaveunica ig_chaveunica,cp.chaveunica cp_chaveunica, cp.codigo,cp.nome,ig.referencia,ig.codbarraforn,itp.precovenda,itp.codigo itp_codigo,itp.codigoproduto itp_codigoproduto , ig.codigo ig_codigo from cadproduto cp " + _
                                "inner join itensgradeproduto ig " & _
                                    "on ig.codigo=cp.chaveunica " & _
                                "inner join itenstabelapreco itp " & _
                                    "on itp.codigoproduto=ig.chaveunica " & _
                                "inner join tabeladepreco tp " & _
                                    "on tp.chaveunica=itp.codigo where isnull(cp.grade,0)=0 and isnull(cp.cor,0)=0 and tp.chaveunica =" & nTabela, adOpenStatic, adLockOptimistic)

Set dbgProdutos.DataSource = rstTmp


SetarDataSourceCampos Me, rstTmp, ""

IniciarUI_DbgProd = True

Exit Function
skdjskjd:
MsgBox Err.Description
End Function



Function IniciarUI_DCTabela() As Boolean
On Error GoTo skdjskjd

dcTabela.BoundColumn = "chaveunica"
dcTabela.ListField = "descricao"
Set dcTabela.RowSource = dDaoProdBasico.GerarResultSet("select chaveunica,descricao from tabeladepreco where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value)

dcTabela.BoundText = RetornaCodigoTabelaDePreco(dDaoProdBasico.GetObjetoConexao)

IniciarUI_DCTabela = True

Exit Function
skdjskjd:
MsgBox Err.Description
End Function


Private Sub mskPreco_GotFocus()
mskPreco.SelStart = 0
mskPreco.SelLength = Len(mskPreco)
End Sub

Private Sub txtCodBarraForn_GotFocus()
txtCodBarraForn.SelStart = 0
txtCodBarraForn.SelLength = Len(txtCodBarraForn)
End Sub

Private Sub txtPesquisarCodbarra_Change()
On Error GoTo skdjsk

If Len(txtPesquisarCodbarra) Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgProdutos.DataSource
    rstTmp.Filter = adFilterNone
    rstTmp.Filter = "CODBARRAFORN LIKE '" & txtPesquisarCodbarra & "*'"
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub txtPesquisarCodigo_Change()
On Error GoTo skdjsk

If IsNumeric(txtPesquisarCodigo) Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgProdutos.DataSource
    rstTmp.Filter = adFilterNone
    rstTmp.Filter = "CODIGO=" & txtPesquisarCodigo
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub txtPesquisarNome_Change()
On Error GoTo skdjsk

If Len(txtPesquisarNome) Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgProdutos.DataSource
    rstTmp.Filter = adFilterNone
    rstTmp.Filter = "NOME LIKE '" & txtPesquisarNome & "*'"
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub txtPesquisarReferencia_Change()
On Error GoTo skdjsk

If Len(txtPesquisarReferencia) Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgProdutos.DataSource
    rstTmp.Filter = adFilterNone
    rstTmp.Filter = "REFERENCIA LIKE '" & txtPesquisarReferencia & "*'"
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub txtReferencia_GotFocus()
txtReferencia.SelStart = 0
txtReferencia.SelLength = Len(txtReferencia)
End Sub



Function IniciarProduto(Nome As String, Referencia As String, CodBarraInt As String, preco As Currency, loja As Integer, nTabelaPreco As Integer) As Boolean
On Error GoTo dsjdkj

If dDaoProdBasico.IniciarTransaction Then
    If IniciarProduto_Acao(Nome, Referencia, CodBarraInt, preco, loja, nTabelaPreco) Then
        dDaoProdBasico.GravarTransacao
        IniciarProduto = True
    Else
        dDaoProdBasico.DefazerTransacao
    End If
End If

IniciarProduto = True
Exit Function
dsjdkj:
MsgBox Err.Description

End Function
Function ValidarNome(Nome As String, codigo As String) As Boolean
On Error GoTo sjdkjsk

If dDaoProdBasico.GerarResultSet("select 1 from cadproduto where nome='" & Nome & "'" & IIf(codigo <> "", " AND CODIGO <>" & codigo, "")).RecordCount > 0 Then
    MsgBox "PRODUTO COM O MESMO NOME JÁ DIGITADO", vbInformation
    ValidarNome = False
Else
    ValidarNome = True
End If




Exit Function
sjdkjsk:
MsgBox Err.Description
End Function
Function ValidarReferencia(Nome As String, codigo As String) As Boolean
On Error GoTo sjdkjsk
Dim SQL As String
SQL = "select 1 from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where ig.referencia='" & Nome & "'" & IIf(codigo <> "", " AND cp.CODIGO <>" & codigo, "")

If dDaoProdBasico.GerarResultSet(SQL).RecordCount > 0 Then
    MsgBox "REFERENCIA JÁ FOI UTILIZADA EM OUTRO PRODUTO", vbInformation
    ValidarReferencia = False
Else
    ValidarReferencia = True
End If




Exit Function
sjdkjsk:
MsgBox Err.Description

End Function
Function ValidarBarraForn(Nome As String, codigo As String) As Boolean
On Error GoTo sjdkjsk
Dim SQL As String
SQL = "select 1 from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where ig.codbarraforn='" & Nome & "'" & IIf(codigo <> "", " AND cp.CODIGO <>" & codigo, "")

If dDaoProdBasico.GerarResultSet(SQL).RecordCount > 0 Then
    MsgBox "CODIGO BARRA JÁ FOI UTILIZADO EM OUTRO PRODUTO", vbInformation
    ValidarBarraForn = False
Else
    ValidarBarraForn = True
End If




Exit Function
sjdkjsk:
MsgBox Err.Description

End Function

Function IniciarProduto_Acao(Nome As String, Referencia As String, CodBarraInt As String, preco As Currency, loja As Integer, nTabelaPreco As Integer) As Boolean
On Error GoTo dsjdkj

Dim SQL As String
Dim NovoProd As Long
Dim NovaCP_ChaveUnica As Long
NovoProd = GerarNovoCodigoTabela(dDaoProdBasico.GetObjetoConexao, "cadproduto", True)
SQL = "insert into cadproduto(codigo,loja,nome,feito,ativado,cor,grade,francionado) values (" & NovoProd & "," & loja & ",'" & Nome & "',1,1,0,0,0)"

If dDaoProdBasico.ExecutaSQL(SQL) Then
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dDaoProdBasico.GerarResultSet("SELECT CHAVEUNICA FROM CADPRODUTO WHERE nome='" & Nome & "' and  CODIGO=" & NovoProd & " AND LOJA=" & loja & " ORDER BY CHAVEUNICA desc")
   If rstTmp.RecordCount > 0 Then
      
      NovaCP_ChaveUnica = rstTmp.Fields("chaveunica").Value
      
      SQL = "INSERT INTO ITENSGRADEPRODUTO(CODIGO,REFERENCIA,CODBARRAFORN,LOJA,JAFEITO) VALUES (" & NovaCP_ChaveUnica & ",'" & Referencia & "','" & CodBarraInt & "'," & loja & ",'S')"
      
      If dDaoProdBasico.ExecutaSQL(SQL) Then
         
         Set rstTmp = dDaoProdBasico.GerarResultSet("SELECT CHAVEUNICA FROM ITENSGRADEPRODUTO WHERE CODIGO=" & NovaCP_ChaveUnica & " AND LOJA=" & loja)
         
         If rstTmp.RecordCount > 0 Then
            NovaCP_ChaveUnica = rstTmp.Fields("chaveunica").Value
            
            Dim rstTmpTabelas As New ADODB.Recordset
            Set rstTmpTabelas = dDaoProdBasico.GerarResultSet("select chaveunica from tabeladepreco")
            
            If rstTmpTabelas.RecordCount > 0 Then
                rstTmpTabelas.MoveFirst
                While Not rstTmpTabelas.EOF
                    If nTabelaPreco = rstTmpTabelas.Fields("chaveunica").Value Then
                        SQL = "insert into itenstabelapreco(codigo,precovenda,codigoproduto) values (" & rstTmpTabelas.Fields("chaveunica").Value & "," & Replace(CStr(preco), ",", ".") & "," & NovaCP_ChaveUnica & ")"
                    Else
                            SQL = "insert into itenstabelapreco(codigo,precovenda,codigoproduto) values (" & rstTmpTabelas.Fields("chaveunica").Value & ",0," & NovaCP_ChaveUnica & ")"
                    End If
                    If Not dDaoProdBasico.ExecutaSQL(SQL) Then Exit Function
                    rstTmpTabelas.MoveNext
                Wend
            End If
             SQL = "insert into estoquefilial(codigoproduto,codigoloja,codigofilial,estoque)" & _
                    "select " & NovaCP_ChaveUnica & ",codigoloja,codigofilial,0 from filial"
                    
            If Not dDaoProdBasico.ExecutaSQL(SQL) Then Exit Function
         End If
      End If
   End If
End If




IniciarProduto_Acao = True
Exit Function
dsjdkj:
MsgBox Err.Description

End Function

