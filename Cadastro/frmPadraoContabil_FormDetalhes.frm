VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmPadraoContabil_FormDetalhes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Padrão Contábil - Detalhamento"
   ClientHeight    =   3510
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6705
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3510
   ScaleWidth      =   6705
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      Height          =   780
      Left            =   60
      TabIndex        =   11
      Top             =   2685
      Width           =   6525
      Begin VB.CommandButton cmdFechar 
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
         Height          =   480
         Left            =   5205
         TabIndex        =   13
         Top             =   180
         Width           =   1245
      End
      Begin VB.CommandButton cmdGravar 
         Caption         =   "&Gravar"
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
         Left            =   135
         TabIndex        =   12
         Top             =   180
         Width           =   1245
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Padrao Contabil"
      Height          =   2565
      Left            =   60
      TabIndex        =   0
      Top             =   105
      Width           =   6510
      Begin MSDataListLib.DataCombo cbIdentificador 
         Height          =   315
         Left            =   3375
         TabIndex        =   10
         Top             =   1425
         Width           =   3060
         _ExtentX        =   5398
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.TextBox txtCodigoIdentificador 
         Height          =   330
         Left            =   2520
         TabIndex        =   8
         Top             =   1425
         Width           =   810
      End
      Begin VB.Frame Frame2 
         Caption         =   "Tipo de Movimento"
         Height          =   1035
         Left            =   195
         TabIndex        =   5
         Top             =   1140
         Width           =   2265
         Begin VB.OptionButton opCredito 
            Caption         =   "Crédito"
            Height          =   210
            Left            =   1200
            TabIndex        =   7
            Top             =   420
            Width           =   945
         End
         Begin VB.OptionButton opDebito 
            Caption         =   "Débito"
            Height          =   210
            Left            =   210
            TabIndex        =   6
            Top             =   405
            Width           =   945
         End
      End
      Begin VB.CommandButton cmdPlanoDeConta 
         Caption         =   "..."
         Height          =   360
         Left            =   6135
         TabIndex        =   4
         Top             =   660
         Width           =   300
      End
      Begin VB.TextBox txtNomeConta 
         Height          =   330
         Left            =   1245
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   675
         Width           =   4875
      End
      Begin VB.TextBox txtConta 
         Height          =   330
         Left            =   195
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   675
         Width           =   1005
      End
      Begin VB.Label Label2 
         Caption         =   "Identificador"
         Height          =   270
         Left            =   2550
         TabIndex        =   9
         Top             =   1140
         Width           =   1005
      End
      Begin VB.Label Label1 
         Caption         =   "Conta"
         Height          =   270
         Left            =   225
         TabIndex        =   1
         Top             =   390
         Width           =   675
      End
   End
End
Attribute VB_Name = "frmPadraoContabil_FormDetalhes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public pPadraoContabilItens As New PadraoContabil_Itens
Public clDadosConta As Collection
Public nCodigoLoja As Integer
Public dDao As New DAO_DinnamuS.conexao

Private Sub cbIdentificador_LostFocus()
On Error GoTo sdskj

txtCodigoIdentificador = cbIdentificador.BoundText


Exit Sub
sdskj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo skdjskj

If ValidarDados() Then
   With pPadraoContabilItens
        .CodigoPadraoContabil = 1
        .Conta = clDadosConta("Codigo")
        .IdentificadorCampo = cbIdentificador.BoundText
        .Tipo = IIf(opCredito.Value, "C", "D")
        .id = .id * -1
   End With
   Unload Me
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Function ValidarDados() As Boolean
On Error GoTo skdjskdj

If Len(Trim(txtConta)) = 0 Then
   MsgBox "Informe a conta !!", vbInformation
   Exit Function
End If

If Not IsNumeric(cbIdentificador.BoundText) Then
    MsgBox "Informe o identificador do Campo", vbExclamation
    Exit Function
End If

If opCredito.Value = False And opDebito.Value = False Then
    MsgBox "Selecione a tipo de movimentação", vbExclamation
    Exit Function
End If


ValidarDados = True

Exit Function
skdjskdj:
MsgBox Err.Description
End Function

Private Sub cmdPlanoDeConta_Click()
        Set frmPlanoDeContasConsultar.dDao = dDao

        frmPlanoDeContasConsultar.nCodigoLoja = nCodigoLoja
        frmPlanoDeContasConsultar.Show 1
        
        Set clDadosConta = frmPlanoDeContasConsultar.clContaSelecionada
        If clDadosConta.Count > 0 Then
           txtConta = clDadosConta("Conta")
                       
           txtNomeConta = Trim(Mid(clDadosConta("Descricao"), InStr(clDadosConta("Descricao"), "-") + 1))
        End If
        
End Sub

Private Sub Form_Load()
On Error GoTo dfhdfjhj


If Not InicializarUI() Then Exit Sub


Exit Sub
dfhdfjhj:
MsgBox Err.Description
End Sub


Function InicializarUI() As Boolean
On Error GoTo djskdjsk

If Not InicializarCbIdentificador() Then Exit Function

If Not Inicializar_Campo() Then Exit Function

InicializarUI = True

Exit Function
djskdjsk:
MsgBox Err.Description
End Function
Function Inicializar_Campo() As Boolean
On Error GoTo skdjsk

With pPadraoContabilItens
     
     Set clDadosConta = PlanoConta_Consultar(.Conta)
     If clDadosConta.Count > 0 Then
        txtConta = clDadosConta("Conta")
        txtNomeConta = clDadosConta("Descricao")
     Else
        txtConta = ""
        txtNomeConta = ""
     End If
     If .IdentificadorCampo > 0 Then
        txtCodigoIdentificador = .IdentificadorCampo
     Else
        txtCodigoIdentificador = ""
     End If
     txtCodigoIdentificador_LostFocus
     If .Tipo <> "" Then
        If .Tipo = "C" Then
           opCredito.Value = True
        Else
           opDebito.Value = True
        End If
     Else
        opCredito.Value = False
        opDebito.Value = False
     End If
     
     
End With


Exit Function
skdjsk:
MsgBox Err.Description
Resume Next
End Function
Function InicializarCbIdentificador() As Boolean
On Error GoTo djskdjsk

Set cbIdentificador.RowSource = dDao.GerarResultSet("select codigo,descricao from financeiro_identificador")
cbIdentificador.ListField = "descricao"
cbIdentificador.BoundColumn = "Codigo"

InicializarCbIdentificador = True

Exit Function
djskdjsk:
MsgBox Err.Description
End Function

Private Sub txtCodigoIdentificador_LostFocus()
On Error GoTo kskjkj


cbIdentificador.BoundText = txtCodigoIdentificador



Exit Sub

kskjkj:
MsgBox Err.Description
End Sub

Public Function PlanoConta_Consultar(nCodigoConta As Integer) As Collection
On Error GoTo sjdks

Dim rstTmp As New ADODB.Recordset
Dim clRetorno As New Collection
Set rstTmp = dDao.GerarResultSet("select codigo,conta,descricao from planodecontas where loja= " & nCodigoLoja & " and codigo=" & nCodigoConta)
With rstTmp
     If .RecordCount > 0 Then
        clRetorno.Add .Fields("Conta").Value, "Conta"
        clRetorno.Add .Fields("descricao").Value, "Descricao"
        clRetorno.Add .Fields("Codigo").Value, "Codigo"
     End If
End With

Set PlanoConta_Consultar = clRetorno

Exit Function
sjdks:
MsgBox Err.Description
End Function
