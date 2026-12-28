VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmConsultarCliente 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consultar Clientes"
   ClientHeight    =   4185
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7755
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4185
   ScaleWidth      =   7755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Lista de Clientes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4200
      Left            =   15
      TabIndex        =   6
      Top             =   -30
      Width           =   7725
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
         Height          =   585
         Left            =   6045
         TabIndex        =   5
         Top             =   3510
         Width           =   1575
      End
      Begin VB.CommandButton cmdEscolher 
         Caption         =   "&Escolher"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   150
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   3525
         Width           =   1575
      End
      Begin VB.Frame Frame2 
         Caption         =   "Localizar"
         Height          =   690
         Left            =   90
         TabIndex        =   7
         Top             =   240
         Width           =   7515
         Begin MSMask.MaskEdBox txtBusca 
            Height          =   300
            Left            =   1680
            TabIndex        =   1
            Top             =   270
            Width           =   4590
            _ExtentX        =   8096
            _ExtentY        =   529
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdPesquisar 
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
            Height          =   300
            Left            =   6285
            TabIndex        =   2
            Top             =   270
            Width           =   1080
         End
         Begin VB.ComboBox cbOpcaoBusca 
            Height          =   315
            ItemData        =   "frmConsultarCliente.frx":0000
            Left            =   165
            List            =   "frmConsultarCliente.frx":0010
            Style           =   2  'Dropdown List
            TabIndex        =   0
            Top             =   270
            Width           =   1560
         End
      End
      Begin MSDataGridLib.DataGrid dbgClientes 
         Height          =   2430
         Left            =   60
         TabIndex        =   3
         Top             =   1005
         Width           =   7515
         _ExtentX        =   13256
         _ExtentY        =   4286
         _Version        =   393216
         AllowUpdate     =   -1  'True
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
         ColumnCount     =   5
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
            DataField       =   "tipocli"
            Caption         =   "Tipo"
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
            DataField       =   "cpf"
            Caption         =   "CPF/CNPJ"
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
            DataField       =   "RG"
            Caption         =   "RG"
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
               ColumnWidth     =   764,787
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4440,189
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1080
            EndProperty
            BeginProperty Column03 
            EndProperty
            BeginProperty Column04 
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmConsultarCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bActiveForm As Boolean
Public cTextoPadrao As String
Public cCampoBuscaPadrao As String


Private Sub cmdEscolher_Click()
On Error GoTo skdjskj


Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgClientes.DataSource
With rstTmp
    If .State <> 0 Then
        If .AbsolutePosition > 0 Then
            Set cClienteRetorno = New Cliente
            cClienteRetorno.idunico = .Fields("idunico").Value
            cClienteRetorno.Codigo = .Fields("codigo").Value
            cClienteRetorno.Nome = .Fields("nome").Value
            cClienteRetorno.CPF = .Fields("cpf").Value
            cClienteRetorno.TipoCli = .Fields("tipocli").Value
            
            Me.Hide
        End If
    End If
End With


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Set cClienteRetorno = New Cliente
Unload Me
End Sub


Function Inicializar_UI() As Boolean
On Error GoTo sfjsdkfj

cbOpcaoBusca = cCampoBuscaPadrao
txtBusca = cTextoPadrao

If Len(Trim(txtBusca)) > 0 Then
    cmdPesquisar_Click
End If

Inicializar_UI = True

Exit Function
sfjsdkfj:
MsgBox Err.Description
End Function

Private Sub Command1_Click()
End Sub

Private Sub cmdPesquisar_Click()
If Len(Trim(txtBusca)) > 0 Then
   If Not Pesquisar(txtBusca, cbOpcaoBusca) Then
       txtBusca.SelStart = 0
       txtBusca.SelLength = Len(txtBusca)
       
   
       txtBusca.SetFocus
       MsgBox "Informação não localizada ", vbExclamation, "Localizar Cliente"
   Else
      dbgClientes.SetFocus
   
   End If
End If
End Sub

Private Sub dbgClientes_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgClientes_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cmdEscolher_Click
ElseIf KeyAscii = 27 Then
       txtBusca.SetFocus
       txtBusca.SelStart = 0
       txtBusca.SelLength = Len(txtBusca)
      
End If
End Sub

Private Sub dbgClientes_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub Form_Activate()
If Not bActiveForm Then

    If Not Inicializar_UI() Then
        MsgBox "Não foi possivel carregar a busca de clientes", vbExclamation, Me.Caption
        Unload Me
        Exit Sub
        
    End If
    bActiveForm = True
End If


End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
    
   Unload Me
ElseIf KeyAscii = 13 Then
    SendKeys "{tab}"

End If
End Sub

Private Sub Form_Load()
bActiveForm = False
End Sub
Function PrepararPesquisar(cCampo As String) As Boolean
On Error GoTo sfjsdkfj
txtBusca.Mask = ""
If txtBusca = "__.___.___/____-__" Or txtBusca = "___.___.___-__" Then
txtBusca = ""
End If
'txtBusca = ""
If cCampo = "CPF" Then
   txtBusca.Mask = "###.###.###-##"
ElseIf cCampo = "CNPJ" Then
    txtBusca.Mask = "##.###.###/####-##"
End If

PrepararPesquisar = True

Exit Function
sfjsdkfj:
MsgBox Err.Description
End Function

Private Sub txtBusca_GotFocus()
PrepararPesquisar cbOpcaoBusca
txtBusca.SelStart = 0
txtBusca.SelLength = Len(txtBusca)
End Sub


Function Pesquisar(cTexto As String, cCampo As String) As Boolean
On Error GoTo sfjsdkfj
Dim rstTmp As New ADODB.Recordset
Dim cCampoBuscaSQL As String

If cCampo = "CODIGO" Then
   If Not IsNumeric(cTexto) Then
     MsgBox "O campo código precisa ser numerico", vbExclamation
     Exit Function
   End If
End If
If cCampo = "CNPJ" Then
   cCampo = "CPF"
End If

Set rstTmp = dDaoDinnamus.GerarResultSet("Select IDUNICO,CODIGO,NOME,CPF,RG,CASE WHEN  TIPOCLI ='F' THEN 'FISICA' ELSE 'JURIDICA' END TIPOCLI from clientes where codigoclienteresp is null and " & cCampo & IIf(cCampo <> "CODIGO", " like '", "=") & cTexto & IIf(cCampo <> "CODIGO", "%'", "") & " order  by nome")
If rstTmp.RecordCount > 0 Then
   Pesquisar = True
End If
Set dbgClientes.DataSource = rstTmp



'Pesquisar = True

Exit Function
sfjsdkfj:
MsgBox Err.Description
End Function

