VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form PerfilComissaoDefinirPercentuais 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Definir Percentuais - Perfil"
   ClientHeight    =   5460
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7815
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   7815
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Caption         =   "Ações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   915
      TabIndex        =   5
      Top             =   4680
      Width           =   6735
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
         Height          =   375
         Left            =   5280
         TabIndex        =   6
         Top             =   90
         Width           =   1200
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DBEDF2&
      Height          =   765
      Left            =   75
      TabIndex        =   2
      Top             =   75
      Width           =   7635
      Begin VB.TextBox txtPerfil 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1200
         TabIndex        =   4
         Top             =   255
         Width           =   6405
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Perfil"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   45
         TabIndex        =   3
         Top             =   255
         Width           =   1140
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Percentuais"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3600
      Left            =   75
      TabIndex        =   0
      Top             =   900
      Width           =   7665
      Begin VB.CheckBox chkPropagarPercentualPerfil 
         BackColor       =   &H00DBEDF2&
         Caption         =   "Propagar Percentuais ao Perfil(s) existente(s) do(s) Vendedor(es)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2265
         TabIndex        =   9
         Top             =   3255
         Value           =   1  'Checked
         Width           =   5340
      End
      Begin MSDataGridLib.DataGrid dbgPercentual 
         Height          =   2985
         Left            =   165
         TabIndex        =   1
         Top             =   255
         Width           =   7260
         _ExtentX        =   12806
         _ExtentY        =   5265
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
         ColumnCount     =   3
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
         BeginProperty Column02 
            DataField       =   "percentual"
            Caption         =   "Percentual"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            BeginProperty Column00 
               ColumnWidth     =   750,047
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4949,858
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   959,811
            EndProperty
         EndProperty
      End
      Begin VB.Label Label3 
         BackColor       =   &H00DBEDF2&
         Caption         =   "< Enter > - Edita Percentual"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   105
         TabIndex        =   8
         Top             =   3285
         Width           =   3090
      End
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   675
      Left            =   90
      TabIndex        =   7
      Top             =   4635
      Width           =   7650
   End
End
Attribute VB_Name = "PerfilComissaoDefinirPercentuais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private daoDinnamus As New DAO_DinnamuS.Conexao
Private cmdComissaoVendedor  As New br_Comissao.ComissaoVendedor
Public nCodigoPerfilComissao As Integer
Public cNomePerfilComissao As String
Public nTipoPerfil As Integer

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub dbgPercentual_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjsk

If KeyAscii = 13 And IsNumeric(dbgPercentual.Columns(0)) Then
   Dim cPercentual As String
   cPercentual = InputBox("Digite o percentual:", "Alterar Percentual", 0)
   
   If IsNumeric(cPercentual) Then
       Dim rstTMp As New ADODB.Recordset
       Dim nTotalRegistro As Integer
       Dim nRegistroAtual As Integer
       
       Dim bRetornoAcao As Boolean
       Set rstTMp = dbgPercentual.DataSource
       nRegistroAtual = rstTMp.AbsolutePosition
       nTotalRegistro = rstTMp.RecordCount
       If nTipoPerfil = 0 Then
          bRetornoAcao = cmdComissaoVendedor.PerfilComissao_AlterarPercentual_GrupoProduto(nCodigoPerfilComissao, dbgPercentual.Columns(0), CCur(cPercentual), IIf(chkPropagarPercentualPerfil.Value = 1, True, False))
       Else
          bRetornoAcao = cmdComissaoVendedor.PerfilComissao_AlterarPercentual_GrupoServico(nCodigoPerfilComissao, dbgPercentual.Columns(0), CCur(cPercentual), IIf(chkPropagarPercentualPerfil.Value = 1, True, False))
       End If
       
       If Not bRetornoAcao Then
          MsgBox "Não foi possível alterar o percentual do grupo", vbInformation, Me.Caption
       Else
          AtualizaGridPercentual
          If nRegistroAtual < nTotalRegistro Then
            dbgPercentual.Row = nRegistroAtual
          End If
           
       End If
    
   End If
End If

Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
 
 If Not cmdComissaoVendedor.PerfilComissao_AtualizaPerfilComissaoGrupoProduto(nCodigoPerfilComissao) Then
    MsgBox "Não foi possível atualizar o perfil de Comissionamento dos grupos de produtos"
 End If
 
 If Not cmdComissaoVendedor.PerfilComissao_AtualizaPerfilComissaoGrupoServico(nCodigoPerfilComissao) Then
    MsgBox "Não foi possível atualizar o perfil de Comissionamento dos grupos de serviços"
 End If
 
 AtualizaGridPercentual
                                                         


End Sub

Sub AtualizaGridPercentual()
On Error GoTo djskdjk
    Me.Caption = "Definir Percentuais - Perfil - ( GRUPO DE" & IIf(nTipoPerfil = 0, " PRODUTOS )", " SERVIÇOS )")
    txtPerfil = cNomePerfilComissao
    Dim cmvComissaoVendedor As New br_Comissao.ComissaoVendedor
    Dim bRetornoAtualizacaoPerfil As Boolean
    If nTipoPerfil = 0 Then
       bRetornoAtualizacaoPerfil = cmvComissaoVendedor.PerfilComissao_AtualizaPerfilComissaoGrupoProduto(nCodigoPerfilComissao)
    Else
       bRetornoAtualizacaoPerfil = cmvComissaoVendedor.PerfilComissao_AtualizaPerfilComissaoGrupoServico(nCodigoPerfilComissao)
    End If
    
    If Not bRetornoAtualizacaoPerfil Then MsgBox "Não foi possível atualizar os dados do grupo (produto/servico) ", vbExclamation, Me.Caption
           
    Set dbgPercentual.DataSource = daoDinnamus.GerarResultSet( _
        IIf(nTipoPerfil = 0, cmvComissaoVendedor.PerfilComissao_ListaPercentuaisGrupoProd(nCodigoPerfilComissao), _
        cmvComissaoVendedor.PerfilComissao_ListaPercentuaisGrupoServ(nCodigoPerfilComissao)) _
        )
Exit Sub
djskdjk:
MsgBox Err.Description
End Sub
Private Sub Form_Load()
daoDinnamus.AbrirConexaoUniversal
End Sub

Private Sub Form_Unload(Cancel As Integer)
daoDinnamus.FechaConexaoUniversal
End Sub
