VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmCalculoPrecos 
   Caption         =   "Calculo de Preço "
   ClientHeight    =   7515
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8415
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   7515
   ScaleWidth      =   8415
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame6 
      Caption         =   "Dados do Produto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1395
      Left            =   90
      TabIndex        =   29
      Top             =   1230
      Width           =   3945
      Begin MSMask.MaskEdBox mskUltimaCompra 
         Height          =   330
         Left            =   1455
         TabIndex        =   2
         Top             =   330
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskPrecoCompra 
         Height          =   330
         Left            =   1455
         TabIndex        =   3
         Top             =   750
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label9 
         Caption         =   "Preço de Compra"
         Height          =   315
         Left            =   90
         TabIndex        =   33
         Top             =   780
         Width           =   1740
      End
      Begin VB.Label Label10 
         Caption         =   "Última Compra"
         Height          =   315
         Left            =   105
         TabIndex        =   30
         Top             =   360
         Width           =   1740
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Atualizar Preços de Venda"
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
      Left            =   4125
      TabIndex        =   14
      Top             =   4620
      Width           =   4065
   End
   Begin VB.Frame Frame5 
      Caption         =   "Preços Atuais"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1515
      Left            =   4155
      TabIndex        =   28
      Top             =   5160
      Width           =   4050
      Begin MSDataGridLib.DataGrid dbgPrecoAtuais 
         Height          =   1005
         Left            =   165
         TabIndex        =   15
         Top             =   315
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   1773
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
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "Descricao"
            Caption         =   "Tabela"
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
               Format          =   "##,##0.00"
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
               ColumnWidth     =   2099,906
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   959,811
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Preços Sugeridos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1515
      Left            =   4110
      TabIndex        =   27
      Top             =   2985
      Width           =   4050
      Begin MSDataGridLib.DataGrid dbgPrecoSugerido 
         Height          =   1005
         Left            =   165
         TabIndex        =   13
         Top             =   315
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   1773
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
            DataField       =   "Descricao"
            Caption         =   "Tabela"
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
               Format          =   "##,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               Locked          =   -1  'True
               ColumnWidth     =   2099,906
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   959,811
            EndProperty
            BeginProperty Column02 
               Object.Visible         =   0   'False
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Lucro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1650
      Left            =   4095
      TabIndex        =   26
      Top             =   1215
      Width           =   4050
      Begin MSDataGridLib.DataGrid dbgTabelas 
         Height          =   1140
         Left            =   165
         TabIndex        =   12
         Top             =   315
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   2011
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
            DataField       =   "Descricao"
            Caption         =   "Tabela"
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
            DataField       =   "lucro"
            Caption         =   "%Lucro"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   2099,906
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   959,811
            EndProperty
            BeginProperty Column02 
               Object.Visible         =   0   'False
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Custos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3990
      Left            =   75
      TabIndex        =   17
      Top             =   2745
      Width           =   3930
      Begin MSMask.MaskEdBox mskIPI_E 
         Height          =   330
         Left            =   1470
         TabIndex        =   4
         Top             =   360
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskIPI_S 
         Height          =   330
         Left            =   1470
         TabIndex        =   5
         Top             =   795
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskComissao 
         Height          =   330
         Left            =   1470
         TabIndex        =   6
         Top             =   1245
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDICM 
         Height          =   330
         Left            =   1485
         TabIndex        =   7
         Top             =   1695
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskCICM 
         Height          =   330
         Left            =   1485
         TabIndex        =   8
         Top             =   2145
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskFrete 
         Height          =   330
         Left            =   1500
         TabIndex        =   9
         Top             =   2595
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskImpostos 
         Height          =   330
         Left            =   1500
         TabIndex        =   10
         Top             =   3030
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOperacional 
         Height          =   330
         Left            =   1500
         TabIndex        =   11
         Top             =   3465
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0.00;(#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label8 
         Caption         =   "Operacional"
         Height          =   315
         Left            =   165
         TabIndex        =   25
         Top             =   3510
         Width           =   1740
      End
      Begin VB.Label Label7 
         Caption         =   "Impostos"
         Height          =   315
         Left            =   150
         TabIndex        =   24
         Top             =   3060
         Width           =   1740
      End
      Begin VB.Label Label6 
         Caption         =   "Frete"
         Height          =   315
         Left            =   150
         TabIndex        =   23
         Top             =   2625
         Width           =   1740
      End
      Begin VB.Label Label5 
         Caption         =   "Crédito ICM"
         Height          =   315
         Left            =   135
         TabIndex        =   22
         Top             =   2175
         Width           =   1740
      End
      Begin VB.Label Label4 
         Caption         =   "Débito ICM"
         Height          =   315
         Left            =   135
         TabIndex        =   21
         Top             =   1725
         Width           =   1740
      End
      Begin VB.Label Label3 
         Caption         =   "Comissão"
         Height          =   315
         Left            =   120
         TabIndex        =   20
         Top             =   1275
         Width           =   1740
      End
      Begin VB.Label Label2 
         Caption         =   "IPI Saída"
         Height          =   315
         Left            =   120
         TabIndex        =   19
         Top             =   825
         Width           =   1740
      End
      Begin VB.Label Label1 
         Caption         =   "IPI Entrada"
         Height          =   315
         Left            =   120
         TabIndex        =   18
         Top             =   390
         Width           =   1740
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Produto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   930
      Left            =   90
      TabIndex        =   16
      Top             =   120
      Width           =   8040
      Begin VB.TextBox txtProduto 
         Appearance      =   0  'Flat
         Height          =   315
         Left            =   180
         TabIndex        =   0
         Top             =   345
         Width           =   1275
      End
      Begin MSDataListLib.DataCombo dcProduto 
         Height          =   315
         Left            =   1485
         TabIndex        =   1
         Top             =   345
         Width           =   6375
         _ExtentX        =   11245
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Text            =   ""
      End
   End
   Begin VB.Frame Frame7 
      Height          =   705
      Left            =   60
      TabIndex        =   31
      Top             =   6780
      Width           =   8250
      Begin VB.CommandButton Command2 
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
         Height          =   450
         Left            =   5925
         TabIndex        =   32
         Top             =   165
         Width           =   2190
      End
   End
End
Attribute VB_Name = "frmCalculoPrecos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ddaoDinnamus As New DAO_DINNAMUS.Conexao

Private Sub Command1_Click()
On Error GoTo kdjskdjsk

If Not ValidaCampos() Then Exit Sub
   
 
If AtualizaDadosPreco_Custo_Venda(txtProduto, Date, Form1.lojaAtual.Recordset!codigo, IIf(IsNumeric(mskPrecoCompra), _
    mskPrecoCompra, 0), IIf(IsNumeric(mskIPI_E), mskIPI_E, 0), IIf(IsNumeric(mskIPI_S), mskIPI_S, 0), _
    IIf(IsNumeric(mskComissao), mskComissao, 0), IIf(IsNumeric(mskDICM), mskDICM, 0), _
    IIf(IsNumeric(mskCICM), mskCICM, 0), IIf(IsNumeric(mskFrete), mskFrete, 0), _
    IIf(IsNumeric(mskImpostos), mskImpostos, 0), IIf(IsNumeric(mskOperacional), mskOperacional, 0)) Then
   LimparTudo
   MsgBox "Registro de preços alterados com sucesso !!!", vbInformation
   
Else
    MsgBox "Não foi possível realizar a operação solicitada!!!" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
    
End If
     
    
    
    
    
Exit Sub
kdjskdjsk:
MsgBox Err.Description
End Sub

Private Sub Command2_Click()
Unload Me
End Sub
Function ValidaCampos() As Boolean
On Error GoTo kjsdksjk

If Not IsNumeric(txtProduto) Then
   MsgBox "Informe um produto !!!", vbInformation, Me.Caption
   Exit Function
End If

ValidaCampos = True

Exit Function
kjsdksjk:
MsgBox Err.Description
End Function


Private Sub dbgTabelas_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgTabelas_KeyPress(KeyAscii As Integer)
On Error GoTo kjskjd

If KeyAscii = 27 Then
   Form_KeyPress KeyAscii
   Exit Sub
End If
If KeyAscii = 13 Then
   If Len(Trim(dbgTabelas.Columns(0))) > 0 Then
      Dim cPercentual  As String
      cPercentual = InputBox("Margem de Lucro sobre a tabela " & dbgTabelas.Columns(0), "Digite o percentual", 0)
      If IsNumeric(cPercentual) Then
         If Not AlterarPercentual_LucroTabela(txtProduto, dbgTabelas.Columns(2), CCur(cPercentual)) Then
            MsgBox "Não foi possível atualizar os dados !!!", vbInformation, Me.Caption
            Exit Sub
         Else
                
             AtualizaLucroSobrePrecoCusto dbgTabelas.Columns(0), CCur(cPercentual)
             PreencheGRID_ProdutosLucros txtProduto, Form1.lojaAtual.Recordset!codigo
             
         End If
      End If
   End If
End If

Exit Sub

kjskjd:
MsgBox Err.Description
End Sub

Private Sub dbgTabelas_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dcProduto_LostFocus()
On Error GoTo skdjsk
If Len(Trim(dcProduto.BoundText)) > 0 Then
    If IsNumeric(dcProduto.BoundText) Then
       txtProduto = dcProduto.BoundText
    Else
       MsgBox "Produto não localizado !!!", vbInformation, Me.Caption
       dcProduto.SetFocus
       Exit Sub
    End If
    
    If Len(Trim(txtProduto)) > 0 Then
       ObterDadosProduto txtProduto
       mskPrecoCompra.SetFocus
    End If
End If
Exit Sub

skdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
If KeyAscii = 27 Then
   LimparTudo
   txtProduto.SetFocus
End If
End Sub

Private Sub Form_Load()
ddaoDinnamus.AbrirConexaoUniversal True
If Not InicializaUI() Then Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
ddaoDinnamus.FechaConexaoUniversal , True
End Sub

Function InicializaUI() As Boolean
On Error GoTo dkjskj


If Not Inicializa_Produto Then Exit Function


InicializaUI = True

Exit Function
dkjskj:
MsgBox Err.Description

End Function

 
Function Inicializa_Produto() As Boolean
On Error GoTo dkjskj

Set dcProduto.RowSource = ddaoDinnamus.GerarResultSet("select cp.codigo  idProduto ,cp.nome from cadproduto cp inner join itensgradeproduto ig on cp.chaveunica=ig.codigo where cp.loja=" & Form1.lojaAtual.Recordset!codigo & " order by cp.nome")
dcProduto.BoundColumn = "idProduto"
dcProduto.ListField = "nome"

Inicializa_Produto = True

Exit Function
dkjskj:
MsgBox Err.Description

End Function

 
Function LocalizaProduto(cTexto As String)
On Error GoTo SDKJSK


Dim rstTmp As New ADODB.Recordset
 
Set rstTmp = ddaoDinnamus.GerarResultSet("select cast(cp.codigo as varchar(10)) +'|' + cast(ig.chaveunica as varchar(10)) idProduto ,cp.nome from cadproduto cp inner join itensgradeproduto ig on cp.chaveunica=ig.codigo where cp.nome like '" & cTexto & "%' and loja=" & Form1.lojaAtual.Recordset!codigo & " order by cp.nome")
With rstTmp
     If .RecordCount > 0 Then
         dcProduto.BoundText = !idProduto
     End If
End With
Exit Function
SDKJSK:
MsgBox Err.Description
End Function
Function ObterDadosProduto(nIdProduto As Integer) As Boolean
On Error GoTo jhdsjhd

If Not ObterDadosProduto_Cadastro(nIdProduto) Then Exit Function

If Not ObterDadosProduto_Custo(nIdProduto) Then Exit Function

If Not ObterDadosProduto_TabelaDepreco(nIdProduto) Then Exit Function

ObterDadosProduto = True
Exit Function
jhdsjhd:
MsgBox Err.Description

End Function

Function ObterDadosProduto_TabelaDepreco(nIdProduto As Integer) As Boolean
On Error GoTo jhdsjhd

Dim cStringSQL As String
cStringSQL = "select tp.descricao, itp.precovenda preco from tabeladepreco tp inner join itenstabelapreco itp  on itp.codigo=tp.chaveunica inner join itensgradeproduto ig on ig.chaveunica=itp.codigoproduto  inner join cadproduto cp on cp.chaveunica=ig.codigo where cp.codigo=" & nIdProduto & "  and cp.loja=" & Form1.lojaAtual.Recordset!codigo & " order by tp.codigo"
Set dbgPrecoAtuais.DataSource = ddaoDinnamus.GerarResultSet(cStringSQL)


ObterDadosProduto_TabelaDepreco = True
Exit Function
jhdsjhd:
MsgBox Err.Description

End Function

Function ObterDadosProduto_Cadastro(nIdProduto As Integer) As Boolean
On Error GoTo jhdsjhd
Dim rstTmp As New ADODB.Recordset
Dim cStringSQL As String

cStringSQL = "select dataultpreco,precodecompra from cadproduto where codigo=" & nIdProduto & " and loja=" & Form1.lojaAtual.Recordset!codigo

Set rstTmp = ddaoDinnamus.GerarResultSet(cStringSQL)

With rstTmp
     
     mskUltimaCompra = IIf(IsNull(!dataultpreco), "", !dataultpreco)
     mskPrecoCompra = IIf(IsNull(!precodecompra), "", !precodecompra)
End With

ObterDadosProduto_Cadastro = True
Exit Function
jhdsjhd:
MsgBox Err.Description

End Function

Function ObterDadosProduto_Custo(nIdProduto As Integer) As Boolean
On Error GoTo jhdsjhd
Dim rstTmp As New ADODB.Recordset
Dim cStringSQL As String

Set rstTmp = ddaoDinnamus.GerarResultSet("select * from cadproduto_custos where produto=" & nIdProduto & " and loja=" & Form1.lojaAtual.Recordset!codigo)

With rstTmp
     If .RecordCount > 0 Then
         mskIPI_E = IIf(IsNull(!ipi_E), 0, !ipi_E)
         mskIPI_S = IIf(IsNull(!ipi_S), 0, !ipi_S)
         mskComissao = IIf(IsNull(!Comissao), 0, !Comissao)
         mskDICM = IIf(IsNull(!ICM_s), 0, !ICM_s)
         mskCICM = IIf(IsNull(!ICM_e), 0, !ICM_e)
         mskFrete = IIf(IsNull(!Frete), 0, !Frete)
         mskImpostos = IIf(IsNull(!Imposto), 0, !Imposto)
         mskOperacional = IIf(IsNull(!Operacional), 0, !Operacional)
     Else
         If Not InicializaProduto(nIdProduto, Form1.lojaAtual.Recordset!codigo) Then
            MsgBox "Não foi possível inicializar o produto !!!" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
            Exit Function
         End If
     End If
     
     PreencheGRID_ProdutosLucros nIdProduto, Form1.lojaAtual.Recordset!codigo
     
End With


ObterDadosProduto_Custo = True
Exit Function
jhdsjhd:
MsgBox Err.Description

End Function
Sub PreencheGRID_ProdutosLucros(nIdProduto As Integer, nLoja As Integer)
On Error GoTo dkfjdkjk

    Set dbgTabelas.DataSource = ddaoDinnamus.GerarResultSet("select tp.codigo , tp.Descricao, clv.lucro from  cadproduto_lucro_venda clv inner join TabeladePreco tp on tp.Codigo=clv.Tabela where tp.Loja=" & nLoja & " and clv.Produto=" & nIdProduto)


Exit Sub
dkfjdkjk:
MsgBox Err.Description


End Sub

Private Sub mskCICM_GotFocus()
mskCICM.SelStart = 0
mskCICM.SelLength = Len(Trim(mskCICM))

End Sub


Private Sub mskCICM_LostFocus()
CalculaPrecoSugeridos
End Sub

Private Sub mskComissao_GotFocus()
mskComissao.SelStart = 0
mskComissao.SelLength = Len(Trim(mskComissao))

End Sub

Private Sub mskComissao_LostFocus()
CalculaPrecoSugeridos
End Sub

Private Sub mskDICM_GotFocus()
mskDICM.SelStart = 0
mskDICM.SelLength = Len(Trim(mskDICM))

End Sub



Private Sub mskDICM_LostFocus()
CalculaPrecoSugeridos
End Sub

Private Sub mskFrete_GotFocus()
mskFrete.SelStart = 0
mskFrete.SelLength = Len(Trim(mskFrete))
End Sub



Private Sub mskFrete_LostFocus()
CalculaPrecoSugeridos
End Sub

Private Sub mskImpostos_GotFocus()
mskImpostos.SelStart = 0
mskImpostos.SelLength = Len(Trim(mskImpostos))
End Sub
 

Private Sub mskImpostos_LostFocus()
CalculaPrecoSugeridos
End Sub

Private Sub mskIPI_E_GotFocus()
mskIPI_E.SelStart = 0
mskIPI_E.SelLength = Len(Trim(mskIPI_E))
End Sub

Private Sub mskIPI_E_LostFocus()
CalculaPrecoSugeridos
End Sub

Private Sub mskIPI_S_GotFocus()
mskIPI_S.SelStart = 0
mskIPI_S.SelLength = Len(Trim(mskIPI_S))

End Sub

Private Sub mskIPI_S_LostFocus()
CalculaPrecoSugeridos
End Sub

Private Sub mskOperacional_GotFocus()
mskOperacional.SelStart = 0
mskOperacional.SelLength = Len(Trim(mskOperacional))
End Sub

Private Sub mskOperacional_LostFocus()

CalculaPrecoSugeridos
End Sub

Private Sub mskPrecoCompra_GotFocus()
mskPrecoCompra.SelStart = 0
mskPrecoCompra.SelLength = Len(Trim(mskPrecoCompra))
End Sub

Private Sub mskUltimaCompra_GotFocus()
mskUltimaCompra.Mask = "99/99/99"
End Sub

 
Private Sub mskUltimaCompra_LostFocus()
mskUltimaCompra.Mask = ""
End Sub

Private Sub txtProduto_LostFocus()
On Error GoTo DKFJDKJ

If IsNumeric(txtProduto) Then
   dcProduto.BoundText = txtProduto
End If

Exit Sub
DKFJDKJ:
MsgBox Err.Description

End Sub

Function InicializaProduto(nIdProduto As Integer, nLoja As Integer) As Boolean
On Error GoTo kjskdjsk
Dim bRetorno As Boolean
 
ddaoDinnamus.IniciarTransaction

bRetorno = InicializaProduto_Acao(nIdProduto, nLoja)

If bRetorno And Not ddaoDinnamus.ErrosTransacao Then
   ddaoDinnamus.GravarTransacao
Else
   ddaoDinnamus.DefazerTransacao
End If

InicializaProduto = bRetorno

Exit Function
kjskdjsk:
MsgBox Err.Description
End Function
Function InicializaProduto_Acao(nIdProduto As Integer, nLoja As Integer) As Boolean
On Error GoTo kjskdjsk


If Not ddaoDinnamus.ExecutaSQL("insert into cadproduto_custos(Produto,loja) values (" & nIdProduto & "," & nLoja & ")") Then Exit Function
 
If Not ddaoDinnamus.ExecutaSQL(" insert into cadproduto_lucro_venda (produto,tabela,lucro) ( select " & nIdProduto & ",codigo,0 from tabeladepreco where loja=" & nLoja & ") ") Then Exit Function
  
InicializaProduto_Acao = True

Exit Function
kjskdjsk:
MsgBox Err.Description
End Function


Function CalculaPrecoSugeridos() As ADODB.Recordset
On Error GoTo dksjkj
Dim rstTabelasPreco As New ADODB.Recordset
Dim rst_PrecoSugeridos As New ADODB.Recordset
Dim nPrecoCusto As Currency

nPrecoCusto = CalculaPrecoSugeridos_Custo()

With rst_PrecoSugeridos
     .Fields.Append "Descricao", adVarChar, 100
     .Fields.Append "Preco", adCurrency, 8
     .Fields.Append "Codigo", adInteger, 8
End With
rst_PrecoSugeridos.Open , , adOpenStatic, adLockOptimistic

Set rstTabelasPreco = ddaoDinnamus.GerarResultSet("select codigo,descricao from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo)

With rstTabelasPreco
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  rst_PrecoSugeridos.AddNew
                  rst_PrecoSugeridos!descricao = !descricao
                  rst_PrecoSugeridos!codigo = !codigo
                  rst_PrecoSugeridos!preco = nPrecoCusto
                  .MoveNext
        Wend
     End If
End With


Set dbgPrecoSugerido.DataSource = rst_PrecoSugeridos

If Not AtualizaGridPrecosSugeridos() Then Exit Function

Exit Function

dksjkj:
MsgBox Err.Description
Resume Next
End Function

Function CalculaPrecoSugeridos_Custo() As Currency
On Error GoTo skdjskjk

Dim nPrecoCompra As Currency
Dim nPrecoCusto As Currency
Dim nComissao As Currency
Dim nFrete As Currency
Dim nOperacional As Currency
Dim nImpostos As Currency
Dim nIPI As Currency
Dim nICM As Currency

nPrecoCompra = IIf(IsNumeric(mskPrecoCompra), mskPrecoCompra, 0)
nIPI = Round(nPrecoCompra * Round((IIf(Not IsNumeric(mskIPI_E), 0, mskIPI_E) - IIf(Not IsNumeric(mskIPI_S), 0, mskIPI_S)) / 100, 2), 2)
nICM = Round(nPrecoCompra * Round((IIf(Not IsNumeric(mskDICM), 0, mskDICM) - IIf(Not IsNumeric(mskCICM), 0, mskCICM)) / 100, 2), 2)
nFrete = Round(nPrecoCompra * Round(IIf(IsNumeric(mskFrete), mskFrete, 0) / 100, 2), 2)
nOperacional = Round(nPrecoCompra * Round(IIf(IsNumeric(mskOperacional), mskOperacional, 0) / 100, 2), 2)
nImpostos = Round(nPrecoCompra * Round(IIf(IsNumeric(mskImpostos), mskImpostos, 0) / 100, 2), 2)
nComissao = Round(nPrecoCompra * Round(IIf(IsNumeric(mskComissao), mskComissao, 0) / 100, 2), 2)

nPrecoCusto = nPrecoCompra + nIPI + nICM + nFrete + nOperacional + nImpostos + nComissao
CalculaPrecoSugeridos_Custo = nPrecoCusto
Exit Function
skdjskjk:
MsgBox Err.Description
End Function


Function LimparTudo()
On Error GoTo dkjskj



mskIPI_E = ""
mskIPI_S = ""
mskComissao = ""
mskDICM = ""
mskCICM = ""
mskFrete = ""
mskImpostos = ""
mskOperacional = ""
mskUltimaCompra = ""
mskPrecoCompra = ""
Set dbgPrecoSugerido.DataSource = Nothing
dbgPrecoSugerido.ReBind
Set dbgTabelas.DataSource = Nothing
dbgTabelas.ReBind
Set dbgPrecoAtuais.DataSource = Nothing
dbgPrecoAtuais.ReBind

dcProduto = ""
txtProduto = ""


Exit Function
dkjskj:
MsgBox Err.Description
End Function

Function AlterarPercentual_LucroTabela(nIdProduto As Integer, nCodigoTabela As Integer, nPercentual As Currency) As Boolean
On Error GoTo ksjdksjk
Dim bRetorno As Boolean
ddaoDinnamus.IniciarTransaction

bRetorno = AlterarPercentual_LucroTabela_Acao(nIdProduto, nCodigoTabela, nPercentual)

If bRetorno And ddaoDinnamus.ErrosTransacao = 0 Then
   ddaoDinnamus.GravarTransacao
Else
   ddaoDinnamus.DefazerTransacao
End If

AlterarPercentual_LucroTabela = bRetorno

Exit Function
ksjdksjk:
MsgBox Err.Description
End Function
Function AlterarPercentual_LucroTabela_Acao(nIdProduto As Integer, nCodigoTabela As Integer, nPercentual As Currency) As Boolean
On Error GoTo ksjdksjk

If Not ddaoDinnamus.ExecutaSQL("update cadproduto_lucro_venda set Lucro=" & nPercentual & " where Produto=" & nIdProduto & "  and Tabela=" & nCodigoTabela) Then Exit Function

AlterarPercentual_LucroTabela_Acao = True

Exit Function
ksjdksjk:
MsgBox Err.Description
End Function
Function AtualizaGridPrecosSugeridos() As Boolean
On Error GoTo dskjskj

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgTabelas.DataSource

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                
                   If Not AtualizaLucroSobrePrecoCusto(!descricao, !lucro) Then Exit Function
                   
                  .MoveNext
        Wend
     End If
End With

AtualizaGridPrecosSugeridos = True

Exit Function
dskjskj:
MsgBox Err.Description

End Function

Function AtualizaLucroSobrePrecoCusto(cNomeTabelas As String, nPercentual As Currency) As Boolean
On Error GoTo dkjskj

Dim rstPrecosSugeridos As New ADODB.Recordset
Dim nPrecoCusto As Currency
nPrecoCusto = CalculaPrecoSugeridos_Custo()
Set rstPrecosSugeridos = dbgPrecoSugerido.DataSource

With rstPrecosSugeridos
     If .RecordCount > 0 Then
        .MoveFirst
        .Find "descricao='" & cNomeTabelas & "'"
        If Not .EOF Then
           !preco = nPrecoCusto + (nPrecoCusto * Round(nPercentual / 100, 2))
        End If
     End If
End With

AtualizaLucroSobrePrecoCusto = True
Exit Function
dkjskj:
MsgBox Err.Description

End Function
Function AtualizaDadosPreco_Custo_Venda(nProduto As Integer, dUltimaCompra As Date, nLoja As Integer, nPrecoCompra As Currency, nIPIE As Currency, nIPIS As Currency, _
                                        nComissao As Currency, nICM_D As Currency, nICM_C As Currency, nFrete As Currency, _
                                        nImpostos As Currency, nOperacional As Currency) As Boolean
On Error GoTo dksjdksj
Dim bRetorno As Boolean

ddaoDinnamus.IniciarTransaction

bRetorno = AtualizaDadosPreco_Custo_Venda_Acao(nProduto, dUltimaCompra, nLoja, nPrecoCompra, nIPIE, nIPIS, _
                                        nComissao, nICM_D, nICM_C, nFrete, _
                                        nImpostos, nOperacional)

If bRetorno And ddaoDinnamus.ErrosTransacao = 0 Then
   ddaoDinnamus.GravarTransacao
Else
   ddaoDinnamus.DefazerTransacao
End If

AtualizaDadosPreco_Custo_Venda = bRetorno

Exit Function
dksjdksj:
MsgBox Err.Description
End Function

Function AtualizaDadosPreco_Custo_Venda_Acao(nProduto As Integer, dUltimaCompra As Date, nLoja As Integer, nPrecoCompra As Currency, nIPIE As Currency, nIPIS As Currency, _
                                        nComissao As Currency, nICM_D As Currency, nICM_C As Currency, nFrete As Currency, _
                                        nImpostos As Currency, nOperacional As Currency) As Boolean
On Error GoTo dksjdksj
Dim rstPrecosSugeridos As New ADODB.Recordset
Dim cStringSQL As String
If Not ddaoDinnamus.ExecutaSQL("update cadproduto set dataultpreco='" & Format(dUltimaCompra, "mm/dd/yy") & "',precodecompra=" & Replace(CStr(nPrecoCompra), ",", ".") & " where Codigo=" & nProduto & " and loja=" & nLoja) Then Exit Function

If Not ddaoDinnamus.ExecutaSQL("update cadproduto_custos set IPI_E=" & Replace(CStr(nIPIE), ",", ".") & _
                              ",IPI_S=" & Replace(CStr(nIPIS), ",", ".") & ",ICM_E=" & Replace(CStr(nICM_C), ",", ".") & _
                              ",ICM_S=" & Replace(CStr(nICM_D), ",", ".") & ",Comissao=" & Replace(CStr(nComissao), ",", ".") & _
                              ",Frete=" & Replace(CStr(nFrete), ",", ".") & ",Imposto=" & Replace(CStr(nImpostos), ",", ".") & _
                              ",Operacional=" & Replace(CStr(nOperacional), ",", ".") & _
                              " where Produto=" & nProduto & " and loja=" & nLoja) Then Exit Function

Set rstPrecosSugeridos = dbgPrecoSugerido.DataSource

With rstPrecosSugeridos
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 cStringSQL = "update itenstabelapreco set Precovenda=" & Replace(CStr(!preco), ",", ".") & " where CodigoProduto in (select ig.chaveunica from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where cp.codigo=" & nProduto & " and cp.loja=" & nLoja & " )  and Codigo in  ( select chaveunica from tabeladepreco where codigo=" & !codigo & " and loja=" & nLoja & " ) "
                 If Not ddaoDinnamus.ExecutaSQL(cStringSQL) Then Exit Function
                 .MoveNext
        Wend
     End If
End With

AtualizaDadosPreco_Custo_Venda_Acao = True

Exit Function
dksjdksj:
MsgBox Err.Description

End Function


