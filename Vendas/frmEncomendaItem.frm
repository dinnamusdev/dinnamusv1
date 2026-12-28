VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmEncomendaItem 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerenciamento de Encomenda"
   ClientHeight    =   7500
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10305
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7500
   ScaleWidth      =   10305
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdIniciarExec 
      Caption         =   "Iniciar Exec. da Encomenda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   7380
      TabIndex        =   27
      Top             =   4065
      Width           =   2865
   End
   Begin VB.Frame Frame7 
      Caption         =   "OBS ENTREGA DO ITEM"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1995
      Left            =   6855
      TabIndex        =   23
      Top             =   4695
      Width           =   3405
      Begin VB.TextBox txtObsEntrega 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   1575
         Left            =   180
         Locked          =   -1  'True
         MaxLength       =   1000
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   24
         Top             =   270
         Width           =   3135
      End
   End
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
      Left            =   7470
      TabIndex        =   22
      Top             =   6825
      Width           =   1680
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
      Height          =   585
      Left            =   945
      TabIndex        =   21
      Top             =   6810
      Width           =   1680
   End
   Begin VB.CommandButton cmdCancelarItem 
      Caption         =   "Cancelar Encomenda &Item"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   180
      TabIndex        =   18
      Top             =   2730
      Width           =   2385
   End
   Begin VB.CommandButton cmdEntrega 
      Caption         =   "&Entregar Encomenda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   7785
      TabIndex        =   17
      Top             =   2730
      Width           =   2385
   End
   Begin VB.CommandButton cmdConcluirEncomenda 
      Caption         =   "&Concluir Encomenda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   4065
      TabIndex        =   16
      Top             =   2730
      Width           =   2385
   End
   Begin VB.Frame Frame6 
      Caption         =   "OBS CONCLUSÃO DO ITEM"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1995
      Left            =   3360
      TabIndex        =   14
      Top             =   4695
      Width           =   3435
      Begin VB.TextBox txtObsConclusao 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   1575
         Left            =   180
         Locked          =   -1  'True
         MaxLength       =   1000
         MultiLine       =   -1  'True
         ScrollBars      =   3  'Both
         TabIndex        =   15
         Top             =   270
         Width           =   3135
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Data da Venda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   8520
      TabIndex        =   12
      Top             =   165
      Width           =   1650
      Begin MSMask.MaskEdBox mskDataVenda 
         Height          =   345
         Left            =   150
         TabIndex        =   13
         Top             =   255
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   609
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14737632
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "DADOS DA VENDA"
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
      Left            =   90
      TabIndex        =   7
      Top             =   195
      Width           =   8415
      Begin VB.TextBox txtCliente 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   2745
         Locked          =   -1  'True
         TabIndex        =   11
         Top             =   285
         Width           =   5610
      End
      Begin VB.TextBox txtCodigo 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Height          =   285
         Left            =   915
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   270
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "CLIENTE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1935
         TabIndex        =   10
         Top             =   315
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "CODIGO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   150
         TabIndex        =   8
         Top             =   330
         Width           =   975
      End
   End
   Begin MSDataGridLib.DataGrid dbgItens 
      Height          =   1530
      Left            =   90
      TabIndex        =   6
      Top             =   1095
      Width           =   10125
      _ExtentX        =   17859
      _ExtentY        =   2699
      _Version        =   393216
      AllowUpdate     =   -1  'True
      Appearance      =   0
      BackColor       =   14737632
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Descrição"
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
         DataField       =   "codcor"
         Caption         =   "Cor"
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
         DataField       =   "codtam"
         Caption         =   "Tamanho"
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
         DataField       =   "quantidade"
         Caption         =   "Qtd"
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
         DataField       =   "previsaoentrega"
         Caption         =   "Prev.Entrega"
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
      BeginProperty Column05 
         DataField       =   "data_inicio_execucao"
         Caption         =   "Inicio Exec."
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
      BeginProperty Column06 
         DataField       =   "dataconclusaoservico"
         Caption         =   "Conclusão"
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
      BeginProperty Column07 
         DataField       =   "dataentrega"
         Caption         =   "Entrega"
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
            ColumnWidth     =   3149,858
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   780,095
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   450,142
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   900,284
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame3 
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
      Height          =   1170
      Left            =   4785
      TabIndex        =   4
      Top             =   3465
      Width           =   2565
      Begin VB.TextBox txtSituacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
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
         Height          =   690
         Left            =   75
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   285
         Width           =   2400
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "DADOS DA ENCOMENDA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2025
      Left            =   90
      TabIndex        =   2
      Top             =   4695
      Width           =   3270
      Begin VB.TextBox txtDadosEncomenda 
         Appearance      =   0  'Flat
         Height          =   1590
         Left            =   45
         MaxLength       =   1000
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   225
         Width           =   3120
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "ITEM SELECIONADO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1170
      Left            =   90
      TabIndex        =   0
      Top             =   3450
      Width           =   4680
      Begin VB.TextBox txtItem 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   105
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   270
         Width           =   4470
      End
   End
   Begin VB.Frame fraEmExecucao 
      Enabled         =   0   'False
      Height          =   630
      Left            =   7380
      TabIndex        =   25
      Top             =   3450
      Width           =   2880
      Begin VB.CheckBox chkEmExecucao 
         Caption         =   "Em Execução"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   540
         TabIndex        =   26
         Top             =   150
         Width           =   1740
      End
   End
   Begin VB.Label Label4 
      BackColor       =   &H00BDD0D0&
      BorderStyle     =   1  'Fixed Single
      Height          =   750
      Left            =   75
      TabIndex        =   20
      Top             =   6720
      Width           =   10200
   End
   Begin VB.Label Label3 
      BackColor       =   &H00BDD0D0&
      BorderStyle     =   1  'Fixed Single
      Height          =   750
      Left            =   90
      TabIndex        =   19
      Top             =   2625
      Width           =   10140
   End
End
Attribute VB_Name = "frmEncomendaItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private capData As New Metodos_Aux.CapturaValores
Public nCodigoVenda As Double
Public nCodigoCliente As Double
Public cNomeCliente As String
Public dDataVenda As Date
Public nIdUnico_Itensorc As Double
Public dDao As DAO_DinnamuS.conexao
Public rstTmpItens As New ADODB.Recordset
Private bGravou As Boolean

Function InicializarUI() As Boolean
On Error GoTo skdjskjdk

txtCodigo = nCodigoVenda
txtCliente = nCodigoCliente & " - " & cNomeCliente
mskDataVenda = dDataVenda

If Not InicializarGrid(nCodigoVenda, nIdUnico_Itensorc) Then
   Exit Function
End If

dbgItens_RowColChange 0, 0 '

txtDadosEncomenda.SetFocus
If nIdUnico_Itensorc > 0 Then
'    fraEmExecucao.Enabled = False
    txtDadosEncomenda.Locked = False
    cmdIniciarExec.Enabled = False
    cmdGravar.Enabled = True
Else
    'fraEmExecucao.Enabled = True
    txtDadosEncomenda.Locked = True
    cmdIniciarExec.Enabled = True
    cmdGravar.Enabled = False
End If

bGravou = False

InicializarUI = True

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function

Private Sub cmdCancelarItem_Click()
On Error GoTo skdjskj
If VerificaAcesso("CANCENCOITEM", , , "Cancelar Encomenda") = 1 Then
    If MsgBox("Confirma o cancelamento da encomenda? ", vbQuestion + vbYesNo, "Cancelar Encomenda") = vbYes Then
       Dim nIdUnico  As Double
       If nIdUnico_Itensorc = 0 Then
          Dim rstTmp As New ADODB.Recordset
          Set rstTmp = dbgItens.DataSource
          With rstTmp
                If .AbsolutePosition > 0 Then
                   nIdUnico = .Fields("idunico")
                End If
          End With
      Else
           nIdUnico = nIdUnico_Itensorc
      End If
      If EncomendaEmExecucao(nIdUnico) Then
         MsgBox "A encomenda esta e execução", vbExclamation
         Exit Sub
      End If
      If EncomendaEnviada(nIdUnico) Then
         MsgBox "A encomenda ja foi enviada", vbExclamation
         Exit Sub
      End If
      If CancelarItemEncomenda(nIdUnico, nCodigoVenda) Then
         MsgBox "Encomenda cancelada com sucesso", vbInformation
         If nIdUnico_Itensorc > 0 Then
            Unload Me
         Else
            InicializarGrid nCodigoVenda, nIdUnico
         End If
      Else
         MsgBox "Não foi possível cancelar a encomenda", vbExclamation
      End If
     
    End If
Else
    MsgBox cMensagemNaoAutorizado, vbExclamation
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdConcluirEncomenda_Click()
On Error GoTo skdjskj
Dim nIdUnico  As Double
If nIdUnico_Itensorc = 0 Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    With rstTmp
          If .AbsolutePosition > 0 Then
             nIdUnico = .Fields("idunico")
          End If
    End With
Else
     nIdUnico = nIdUnico_Itensorc
End If

If SituacaoEncomenda(nIdUnico) = "CONCLUIDO" Then
   MsgBox "A ENCOMENDA JÁ FOI CONCLUÍDA", vbExclamation
   Exit Sub
End If
If VerificaAcesso("CONCENCOITEM", , , "Conclusão da Encomenda") = 1 Then
    If MsgBox("Confirma o conclusão da encomenda? ", vbQuestion + vbYesNo, "Conclusão Encomenda") = vbYes Then
       
       Dim dDataConclusao As Date
       Dim cTexto As String
       Dim clRetorno As New Collection
       Set clRetorno = CapturarData("Data da Conclusão", True)
       
       If clRetorno.Count > 0 Then
          
         
         dDataConclusao = clRetorno(1)
         cTexto = clRetorno(2)
         
         If ConcluirEncomenda(nIdUnico, dDataConclusao, cTexto) Then
            MsgBox "Encomenda Concluida com sucesso", vbInformation
            If nIdUnico_Itensorc > 0 Then
               Unload Me
            Else
               InicializarGrid nCodigoVenda, nIdUnico
            End If
         Else
            MsgBox "Não foi possível concluir a encomenda", vbExclamation
         End If
      Else
            MsgBox "Não foi informado a data da conclusão da encomenda", vbExclamation
      End If
     
    End If
Else
        MsgBox cMensagemNaoAutorizado, vbExclamation
End If
Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdEntrega_Click()
On Error GoTo skdjskj
Dim nIdUnico  As Double
If nIdUnico_Itensorc = 0 Then
     Dim rstTmp As New ADODB.Recordset
     Set rstTmp = dbgItens.DataSource
     With rstTmp
           If .AbsolutePosition > 0 Then
              nIdUnico = .Fields("idunico")
           End If
     End With
Else
     nIdUnico = nIdUnico_Itensorc
End If

If SituacaoEncomenda(nIdUnico) = "ENTREGUE" Then
    MsgBox "A ENCOMENDA JA FOI ENTREGUE", vbExclamation
    Exit Sub
End If


If VerificaAcesso("ENTRENCOITEM", , , "Entrega da Encomenda") = 1 Then
    If MsgBox("Confirma o entrega da encomenda? ", vbQuestion + vbYesNo, "Entrega Encomenda") = vbYes Then
       
       If SituacaoEncomenda(nIdUnico) <> "CONCLUIDO" Then
          MsgBox "A encomnda precisa estar CONCLUIDA para ser ENTREGUE", vbExclamation
          Exit Sub
       End If
       
       
       Dim dDataConclusao As Date
       Dim cTexto As String
       Dim clRetorno As New Collection
       Set clRetorno = CapturarData("Data da Entrega", True)
       
       If clRetorno.Count > 0 Then
          
         
         
         dDataConclusao = clRetorno(1)
         cTexto = clRetorno(2)
         If EntregaEncomenda(nIdUnico, dDataConclusao, cTexto) Then
            MsgBox "Encomenda entregue com sucesso", vbInformation
            If nIdUnico_Itensorc > 0 Then
               Unload Me
            Else
               InicializarGrid nCodigoVenda, nIdUnico
            End If
         Else
            MsgBox "Não foi possível entregar a encomenda", vbExclamation
         End If
      Else
            MsgBox "Não foi informado a data da entrega da encomenda", vbExclamation
      End If
     
    End If
Else
    MsgBox cMensagemNaoAutorizado, vbExclamation
End If
Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdFechar_Click()
bGravou = False
Unload Me
End Sub
Public Function EncomendaEmExecucao(nIdItensorc As Double) As Boolean
On Error GoTo skdjskjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select isnull(em_execucao_encomenda,0) emexec from itensorc where idunico=" & nIdItensorc)
With rstTmp
     If .AbsolutePosition > 0 Then
         EncomendaEmExecucao = rstTmp.Fields("emexec").Value
     End If
End With

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Public Function EncomendaEnviada(nIdItensorc As Double) As Boolean
On Error GoTo skdjskjdk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDao.GerarResultSet("select * from sincronismo_envio where data + hora >=(select ultimamodificacao from itensorc where idunico=" & nIdItensorc & ")")
With rstTmp
     If .RecordCount > 0 Then
         EncomendaEnviada = True
     End If
End With

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function


Public Function SituacaoEncomenda(nIdItensorc As Double) As String
On Error GoTo skdjskjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select isnull(situacaoencomenda,'') situacao from itensorc where idunico=" & nIdItensorc)
With rstTmp
     If .AbsolutePosition > 0 Then
         SituacaoEncomenda = rstTmp.Fields("situacao").Value
     End If
End With




Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Public Function ConcluirEncomenda(nIdItensorc As Double, dDataConclusao As Date, cTextoConclusao As String) As Boolean
On Error GoTo skdjskjdk

ConcluirEncomenda = dDao.ExecutaSQL("update itensorc set em_execucao_encomenda=0,situacaoencomenda='CONCLUIDO',dataconclusaoservico='" & Format(dDataConclusao, "mm/dd/yy") & "',obsconclusao='" & cTextoConclusao & "' where idunico=" & nIdItensorc)


Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Public Function EntregaEncomenda(nIdItensorc As Double, dDataEntrega As Date, cTextoEntrega As String) As Boolean
On Error GoTo skdjskjdk

EntregaEncomenda = dDao.ExecutaSQL("update itensorc set situacaoencomenda='ENTREGA',dataentrega='" & Format(dDataEntrega, "mm/dd/yy") & "',obsentrega='" & cTextoEntrega & "' where idunico=" & nIdItensorc)


Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Public Function ExecutarEncomenda(nIdItensorc As Double)
On Error GoTo skdjskjdk

ExecutarEncomenda = dDao.ExecutaSQL("update itensorc set em_execucao_encomenda=1,data_inicio_execucao=getdate() where idunico=" & nIdItensorc)


Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Public Function CancelarExecutarEncomenda(nIdItensorc As Double)
On Error GoTo skdjskjdk

CancelarExecutarEncomenda = dDao.ExecutaSQL("update itensorc set em_execucao_encomenda=0,data_inicio_execucao=null where idunico=" & nIdItensorc)


Exit Function
skdjskjdk:
MsgBox Err.Description

End Function


Public Function GravarDadoseEncomenda(nIdItensorc As Double, cDadosEncomenda As String, cSituacao As String, dPrevisaoDeEntrega As Date)
On Error GoTo skdjskjdk

GravarDadoseEncomenda = dDao.ExecutaSQL("update itensorc set dadosencomenda='" & cDadosEncomenda & "'," & IIf(Len(Trim(cSituacao)) > 0, "situacaoencomenda='" & cSituacao & "'", "") & ",previsaoentrega='" & Format(dPrevisaoDeEntrega, "mm/dd/yy") & "' where idunico=" & nIdItensorc)


Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Public Function CancelarItemEncomenda(nIdItensorc As Double, nCodigoVendaEncomenda As Double)
On Error GoTo skdjskjdk

If dDao.ExecutaSQL("update itensorc set dadosencomenda=null,obsentrega=null, situacaoencomenda=null,previsaoentrega=null,dataconclusaoservico=null,dataentrega=null,obsconclusao=null where idunico=" & nIdItensorc) Then
    If dDao.ExecutaSQL("delete from parcorc where codigo=" & nCodigoVendaEncomenda & " and  controle in (select controle from pagtoorc where codigo = " & nCodigoVendaEncomenda & "and destino ='** ENCOMENDA **')") Then
       CancelarItemEncomenda = dDao.ExecutaSQL("delete from pagtoorc where codigo=" & nCodigoVendaEncomenda & " and destino ='** ENCOMENDA **'")
    End If
End If

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function


Private Sub cmdGravar_Click()
On Error GoTo skdjskj
If EncomendaEmExecucao(nIdUnico_Itensorc) Then
    MsgBox "A encomenda esta e execução", vbExclamation
    Exit Sub
End If
If EncomendaEnviada(nIdUnico_Itensorc) Then
    MsgBox "A encomenda ja foi enviada", vbExclamation
    Exit Sub
End If
If Not txtDadosEncomenda.Locked Then
    If Len(Trim(txtDadosEncomenda)) > 0 Then
    
        Dim dDataPrevisaoEntrega As Date
        Dim clRetorno As New Collection
        
        Set clRetorno = CapturarData("Previsão de Entrega", False)
        
        If clRetorno.Count > 0 Then
            dDataPrevisaoEntrega = clRetorno(1)
            Dim cSituacao As String
            If Not txtDadosEncomenda.Locked Then
               cSituacao = "ENCOMENDADO"
            End If
            
            
            If Not GravarDadoseEncomenda(nIdUnico_Itensorc, txtDadosEncomenda, cSituacao, dDataPrevisaoEntrega) Then
                MsgBox cMensagemProcedimentoNaoConcluido, vbExclamation
            Else
                Unload Me
            End If
        Else
            MsgBox "Não foi informado uma data válida", vbExclamation
        End If
    Else
        MsgBox "A encomenda não sera gravada sem informação", vbExclamation
        txtDadosEncomenda.SetFocus
        
    End If
End If
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Command3_Click()

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdIniciarExec_Click()
On Error GoTo skdjskdjk
Dim cTipoOp As String
cTipoOp = IIf(cmdIniciarExec.Caption Like "*Iniciar*", "Iniciar", "Cancelamento")

If MsgBox("Confirma o " & cTipoOp & " da execução do atendimento?", vbQuestion + vbYesNo) = vbYes Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    With rstTmp
        If .AbsolutePosition > 0 Then
            If cTipoOp = "Iniciar" Then
                If ExecutarEncomenda(rstTmp.Fields("idunico")) Then
                   chkEmExecucao.Value = 1
                   DefinirCaptionBotaoExec "Cancel."
                   InicializarGrid nCodigoVenda, 0
                End If
            Else
                If CancelarExecutarEncomenda(rstTmp.Fields("idunico")) Then
                   chkEmExecucao.Value = 0
                   DefinirCaptionBotaoExec "Iniciar"
                   InicializarGrid nCodigoVenda, 0
                End If
            End If
        End If
    End With
End If
Exit Sub
skdjskdjk:
MsgBox Err.Description
End Sub
Sub DefinirCaptionBotaoExec(cTitulo As String)
On Error GoTo skjdaskj

If cTitulo = "Cancel." Then
   cmdIniciarExec.Caption = Replace(cmdIniciarExec.Caption, "Iniciar", "Cancel.")
Else
   cmdIniciarExec.Caption = Replace(cmdIniciarExec.Caption, "Cancel.", "Iniciar")
End If

Exit Sub
skjdaskj:
MsgBox Err.Description
End Sub
Private Sub dbgItens_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgItens.DataSource
With rstTmp
    If .AbsolutePosition > 0 Then
        txtItem = IIf(IsNull(.Fields("descricao")), "", .Fields("descricao"))
        txtDadosEncomenda = IIf(IsNull(.Fields("dadosencomenda")), "", .Fields("dadosencomenda"))
        txtObsEntrega = IIf(IsNull(.Fields("obsentrega")), "", .Fields("obsentrega"))
        txtObsConclusao = IIf(IsNull(.Fields("obsconclusao")), "", .Fields("obsconclusao"))
        txtSituacao = IIf(IsNull(.Fields("situacaoencomenda")), "", .Fields("situacaoencomenda"))
        chkEmExecucao.Value = IIf(IsNull(.Fields("em_execucao_encomenda").Value), 0, IIf(rstTmp.Fields("em_execucao_encomenda").Value, 1, 0))
        If chkEmExecucao.Value = 0 Then
            DefinirCaptionBotaoExec "Iniciar"
        Else
            DefinirCaptionBotaoExec "Cancel."
        End If
           
        
    End If
End With


Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub FlatBttn1_Click()

End Sub

Private Sub Form_Activate()

If Not InicializarUI() Then
    Unload Me
End If
  
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
    cmdFechar_Click
    KeyAscii = 0
End If
End Sub

Private Sub Form_Load()
On Error GoTo skdjskjdk

'dDao.AbrirConexaoUniversal True

'dDao.IniciarTransaction

Exit Sub
skdjskjdk:
MsgBox Err.Description
End Sub
Function InicializarGrid(nVenda As Double, nIdUnico_Itensorc As Double) As Boolean
On Error GoTo skdjskjdk

Set dbgItens.DataSource = dDao.GerarResultSet("select * from itensorc where codigo=" & nCodigoVenda & IIf(nIdUnico_Itensorc > 0, " and idunico=" & nIdUnico_Itensorc, ""))

InicializarGrid = True

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Function CapturarData(cTipoData As String, bCapturarTexto As Boolean) As Collection
On Error GoTo skdjskjdk
Set capData = New Metodos_Aux.CapturaValores
capData.Iniciar cTipoData, Me.Top + Me.Top / 2, Me.Left + Me.Left / 2
capData.AddCampo "Data.:", "99/99/99", "dd/mm/yyyy", date, eData
If bCapturarTexto Then
   capData.AddNovaLinha
   capData.AddCampo "Obs..:", "", "", "", eSemValidacao
End If

Set CapturarData = capData.Exibir

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function

