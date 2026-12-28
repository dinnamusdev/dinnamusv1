VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form PedidoRegistrar_Lote 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Discriminação dos Lote"
   ClientHeight    =   7350
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10245
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7350
   ScaleWidth      =   10245
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame5 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      ForeColor       =   &H80000008&
      Height          =   690
      Left            =   90
      TabIndex        =   7
      Top             =   6540
      Width           =   10065
      Begin VB.CommandButton Command2 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   8355
         TabIndex        =   8
         Top             =   120
         Width           =   1665
      End
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "Lote(s) do Item "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3360
      Left            =   105
      TabIndex        =   2
      Top             =   3120
      Width           =   10035
      Begin VB.Frame Frame4 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Lotes Cadastrados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   105
         TabIndex        =   4
         Top             =   285
         Width           =   6240
         Begin VB.Frame Frame6 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            ForeColor       =   &H80000008&
            Height          =   1935
            Left            =   120
            TabIndex        =   9
            Top             =   240
            Width           =   5970
            Begin VB.CommandButton cmdDefinirLote 
               Caption         =   "&Aplicar Lote/Quantidade >>>"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   600
               Left            =   3645
               Style           =   1  'Graphical
               TabIndex        =   20
               Top             =   240
               Width           =   2145
            End
            Begin VB.TextBox txtQuantidade 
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
               Height          =   315
               Left            =   1545
               TabIndex        =   16
               Top             =   570
               Width           =   1245
            End
            Begin VB.TextBox txtNomeFabricante 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   285
               Left            =   1755
               TabIndex        =   12
               Top             =   1125
               Width           =   4095
            End
            Begin VB.TextBox txtFabricacao 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   285
               Left            =   1755
               TabIndex        =   11
               Top             =   1500
               Width           =   1260
            End
            Begin VB.TextBox txtDataValidade 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   285
               Left            =   4440
               TabIndex        =   10
               Top             =   1500
               Width           =   1410
            End
            Begin MSDataListLib.DataCombo dcLotesCadastrados 
               Height          =   360
               Left            =   1545
               TabIndex        =   17
               Top             =   165
               Width           =   2025
               _ExtentX        =   3572
               _ExtentY        =   635
               _Version        =   393216
               Appearance      =   0
               Style           =   2
               Text            =   ""
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.Line Line1 
               X1              =   0
               X2              =   5940
               Y1              =   990
               Y2              =   990
            End
            Begin VB.Label Label4 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " Lote"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   150
               TabIndex        =   19
               Top             =   165
               Width           =   1350
            End
            Begin VB.Label Label5 
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " Quantidade"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   315
               Left            =   135
               TabIndex        =   18
               Top             =   570
               Width           =   1350
            End
            Begin VB.Label Label1 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " Fabricante"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   135
               TabIndex        =   15
               Top             =   1125
               Width           =   1590
            End
            Begin VB.Label Label2 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " Data/Fabricação"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   135
               TabIndex        =   14
               Top             =   1500
               Width           =   1590
            End
            Begin VB.Label Label3 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " Data/Validade"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000008&
               Height          =   285
               Left            =   3045
               TabIndex        =   13
               Top             =   1500
               Width           =   1350
            End
         End
         Begin VB.CommandButton Command1 
            Caption         =   "&Manutenção do(s) Lote(s)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   120
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   2220
            Width           =   2490
         End
      End
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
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
         ForeColor       =   &H80000008&
         Height          =   2865
         Left            =   6465
         TabIndex        =   3
         Top             =   270
         Width           =   3405
         Begin VB.CommandButton cmdRemoverLote 
            Caption         =   "&Remover Lote Aplicado"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   105
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   2385
            Width           =   3195
         End
         Begin MSDataGridLib.DataGrid dbgLoteItem 
            Height          =   2130
            Left            =   105
            TabIndex        =   5
            Top             =   240
            Width           =   3165
            _ExtentX        =   5583
            _ExtentY        =   3757
            _Version        =   393216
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
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   "IdLote"
               Caption         =   "Lote"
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
               DataField       =   "QtLoteProduto"
               Caption         =   "Quantidade"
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
                  ColumnWidth     =   1665,071
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   975,118
               EndProperty
            EndProperty
         End
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "Itens da Nota"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3030
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   9945
      Begin MSDataGridLib.DataGrid dbgItensNota 
         Height          =   2610
         Left            =   120
         TabIndex        =   1
         Top             =   315
         Width           =   9555
         _ExtentX        =   16854
         _ExtentY        =   4604
         _Version        =   393216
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
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "descricao"
            Caption         =   "Produto"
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
            DataField       =   "preco"
            Caption         =   "Preço"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "Quantidade"
            Caption         =   "Quantidade"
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
            DataField       =   "idunico"
            Caption         =   "idProduto"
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
            MarqueeStyle    =   3
            BeginProperty Column00 
               ColumnWidth     =   6059,906
            EndProperty
            BeginProperty Column01 
               Alignment       =   1
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnWidth     =   1244,976
            EndProperty
            BeginProperty Column03 
               Object.Visible         =   0   'False
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "PedidoRegistrar_Lote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nIdDadosPed As Long
Private ddDaoDinnamus As New DAO_DINNAMUS.Conexao

Private Sub cmdDefinirLote_Click()
On Error GoTo kdsk

If Len(Trim(dbgItensNota.Columns(3))) > 0 Then
   If Len(Trim(dcLotesCadastrados)) = 0 Then
      MsgBox "Informe um lote para executar esta operação", vbInformation, Me.Caption
      Exit Sub
   End If
   If Not IsNumeric(txtQuantidade) Or txtQuantidade = "0" Then
      MsgBox "Informe uma quantidade válida para executar esta operação", vbInformation, Me.Caption
      Exit Sub
   End If
   Dim rstItensLote As New ADODB.Recordset
   Set rstItensLote = dbgLoteItem.DataSource
   With rstItensLote
        Dim nQtLoteLancado As Currency
        If .RecordCount > 0 Then
           MsgBox "Somente um lote sera permitido para esta operação", vbInformation, Me.Caption
           Exit Sub
           
           .Find "idLote='" & dcLotesCadastrados & "'"
           If Not .EOF Then
              MsgBox "O lote " & dcLotesCadastrados & " já foi incluído no produto selecionado", vbExclamation, Me.Caption
              Exit Sub
           End If
           .MoveFirst
           While Not .EOF
                      nQtLoteLancado = nQtLoteLancado + !QtLoteProduto
                      .MoveNext
           Wend
       
          
        End If
        If nQtLoteLancado + CCur(txtQuantidade) > CCur(dbgItensNota.Columns(2)) Then
           MsgBox "A quantidade informada no lote " & dcLotesCadastrados & " é superior a Quantidade do Item", vbInformation, Me.Caption
           Exit Sub
        End If
        
        
   End With
    
   Dim pclPedidoCompraLote As New pc_Lote
   With pclPedidoCompraLote
        .PedidoCompra_LoteProdutoVO.idLote = dcLotesCadastrados
        .PedidoCompra_LoteProdutoVO.idProduto = dbgItensNota.Columns(3)
        .PedidoCompra_LoteProdutoVO.QtLoteProduto = txtQuantidade
        If Not .PedidoCompra_IncluirLoteProduto(pclPedidoCompraLote.PedidoCompra_LoteProdutoVO) Then
           MsgBox "Não foi possível incluir a quantidade do lote no Item", vbInformation, Me.Caption
           Exit Sub
        Else
           atualizaDadosGrid_LoteQt dbgItensNota.Columns(3)
           txtQuantidade = ""
           dcLotesCadastrados.BoundText = ""
        End If
   End With
   Set pclPedidoCompraLote = Nothing
End If

Exit Sub
kdsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
ManutencaoLotes.Show 1
Inicializa_UI_Pedido_Registrar
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub cmdRemoverLote_Click()
On Error GoTo dskdjskj

If Len(Trim(dbgLoteItem.Columns(1))) > 0 Then
   If MsgBox("Confirma a exclusão da quantidade do lote ?", vbInformation + vbYesNo, Me.Caption) = vbNo Then Exit Sub
   Dim pclPedidoCompraLote As New pc_Lote
   With pclPedidoCompraLote
        .PedidoCompra_LoteProdutoVO.idLote = dbgLoteItem.Columns(0)
        .PedidoCompra_LoteProdutoVO.idProduto = dbgItensNota.Columns(3)
        If Not .PedidoCompra_RemoverLoteProduto(pclPedidoCompraLote.PedidoCompra_LoteProdutoVO) Then
           MsgBox "Não foi possível remover a quantidade do lote ", vbInformation, Me.Caption
           Exit Sub
        Else
           atualizaDadosGrid_LoteQt dbgItensNota.Columns(3)
        End If
   End With
End If



Exit Sub
dskdjskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgItensNota_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdskjk


   If IsNumeric(dbgItensNota.Columns(3)) Then
      atualizaDadosGrid_LoteQt dbgItensNota.Columns(3)
      txtQuantidade = dbgItensNota.Columns(2)
   Else
      Set dbgLoteItem.DataSource = Nothing
   End If



Exit Sub
skdskjk:
MsgBox Err.Description
End Sub

Private Sub dcLotesCadastrados_Change()
On Error GoTo skdjsk

If Len(Trim(dcLotesCadastrados)) > 0 Then
   AtualizaDadosLote dcLotesCadastrados
End If

Exit Sub

skdjsk:
MsgBox Err.Description

End Sub

Private Sub Form_Load()
        ddDaoDinnamus.AbrirConexaoUniversal True
        Inicializa_UI_Pedido_Registrar
        dcLotesCadastrados_Change
End Sub

Private Sub Form_Unload(Cancel As Integer)
        ddDaoDinnamus.AbrirConexaoUniversal True
        
End Sub


Function Inicializa_UI_Pedido_Registrar() As Boolean
On Error GoTo sdkjskj

 
Set dbgItensNota.DataSource = ddDaoDinnamus.GerarResultSet("select ip.idunico,ip.descricao,ip.preco,ip.quantidade from itensped ip  " & _
                                                           "inner join itensgradeproduto ig on ig.chaveunica=ip.codprod " & _
                                                           "inner join cadproduto cp on cp.chaveunica=ig.codigo " & _
                                                           "where ip.codigo=" & nIdDadosPed & " and cp.lote=1")
 
If Not IsNumeric(dbgItensNota.Columns(3)) Then
   MsgBox "Não existe(em) nenhum item com o controle de lote habilitado nesta nota", vbInformation, Me.Caption
   Exit Function
End If

Set dcLotesCadastrados.RowSource = ddDaoDinnamus.GerarResultSet("select idLote from Lotes")
dcLotesCadastrados.ListField = "idLote"
atualizaDadosGrid_LoteQt dbgItensNota.Columns(3)
Inicializa_UI_Pedido_Registrar = True

Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Sub AtualizaDadosLote(cIdLote As String)
On Error GoTo sjdsjhdj

Dim rstTMp As New ADODB.Recordset

Set rstTMp = ddDaoDinnamus.GerarResultSet("select lt.*, fb.nome  from lotes lt inner join fabricante fb on lt.Fabricante=fb.codigo  where lt.idLote='" & cIdLote & "'")
With rstTMp
      If .RecordCount > 0 Then
          txtDataValidade = IIf(IsNull(!DataValidade), "", !DataValidade)
          txtFabricacao = IIf(IsNull(!DataFabricacao), "", !DataFabricacao)
          txtNomeFabricante = IIf(IsNull(!Nome), "", !Nome)
      End If
      
      
End With

Exit Sub
sjdsjhdj:
MsgBox Err.Description
End Sub

Sub atualizaDadosGrid_LoteQt(nIdProduto As Long)
On Error GoTo skdjskj

Set dbgLoteItem.DataSource = ddDaoDinnamus.GerarResultSet("select * from itensped_lote where idProduto=" & nIdProduto)


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

