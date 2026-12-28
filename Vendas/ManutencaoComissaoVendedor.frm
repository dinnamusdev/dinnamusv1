VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ManutencaoComissaoVendedor 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Manutenção das Comissões dos Vendedores"
   ClientHeight    =   4725
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9630
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4725
   ScaleWidth      =   9630
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      Height          =   540
      Left            =   7650
      TabIndex        =   2
      Top             =   4140
      Width           =   1920
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Consulta de Venda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   120
      TabIndex        =   3
      Top             =   90
      Width           =   9315
      Begin MSMask.MaskEdBox txtData 
         Height          =   300
         Left            =   7290
         TabIndex        =   10
         Top             =   315
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin VB.TextBox txtVendedor 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3645
         Locked          =   -1  'True
         TabIndex        =   5
         Top             =   330
         Width           =   3015
      End
      Begin VB.TextBox txtNumeroVenda 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   1050
         TabIndex        =   0
         Top             =   330
         Width           =   1080
      End
      Begin VB.Label Label4 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Data"
         Height          =   270
         Left            =   6825
         TabIndex        =   9
         Top             =   345
         Width           =   2145
      End
      Begin VB.Label Label2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nome do Vendedor"
         Height          =   270
         Left            =   2175
         TabIndex        =   6
         Top             =   375
         Width           =   2145
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Venda Nro"
         Height          =   270
         Left            =   135
         TabIndex        =   4
         Top             =   375
         Width           =   2145
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Itens do Orçamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3045
      Left            =   105
      TabIndex        =   7
      Top             =   1095
      Width           =   9465
      Begin MSDataGridLib.DataGrid dbgItensOrc 
         Height          =   2430
         Left            =   75
         TabIndex        =   1
         Top             =   315
         Width           =   9330
         _ExtentX        =   16457
         _ExtentY        =   4286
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
            DataField       =   "Nome"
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
            DataField       =   "Cor"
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
         BeginProperty Column03 
            DataField       =   "Tamanho"
            Caption         =   "Tam"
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
            DataField       =   "PercComissao"
            Caption         =   "%Comissao"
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
               ColumnWidth     =   854,929
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4470,236
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1349,858
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   959,811
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   989,858
            EndProperty
         EndProperty
      End
      Begin VB.Label Label3 
         BackColor       =   &H00E0E0E0&
         Caption         =   "< Enter > - Altera comissão do item"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   195
         TabIndex        =   8
         Top             =   2745
         Width           =   4065
      End
   End
End
Attribute VB_Name = "ManutencaoComissaoVendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub dbgItensOrc_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgItensOrc_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   LimpaCampos
   KeyAscii = 0
   txtNumeroVenda = ""
   txtNumeroVenda.SetFocus
ElseIf KeyAscii = 13 Then
       Dim cPercentual As String
       cPercentual = InputBox("Informe o percentual", "Alteração do percentual de comissão", "0")
       If IsNumeric(cPercentual) Then
            Dim nLinhaAtual As Integer
            nLinhaAtual = dbgItensOrc.Row
            Dim rstTmp As New ADODB.Recordset
            Set rstTmp = dbgItensOrc.DataSource
            If rstTmp.AbsolutePosition > 0 Then
               If Not AlteraComissao(rstTmp!Idunico, CCur(cPercentual)) Then
                  MsgBox "Não foi possível alterar a comissão" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
               Else
                  Set dbgItensOrc.DataSource = ConsultaItensOrc(txtNumeroVenda)
                  dbgItensOrc.Row = nLinhaAtual
               End If
            End If
       Else
           MsgBox "Informe um valor válido !!!", vbInformation, Me.Caption
       End If
End If
End Sub

Private Sub dbgItensOrc_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub Form_Activate()
AbrirConexaoUniversal True
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
        Unload Me
End If

End Sub

Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
End Sub

Function ConsultaDadosVenda(nCodigo) As Collection
On Error GoTo kdkfjdk
Dim rstDados As New ADODB.Recordset
Dim clDados As New Collection


Set rstDados = cnConexaoUniversal.Execute("select vendedor,data from dadosorc where codigo=" & nCodigo & " and recebido='S'")
With rstDados
     If .RecordCount > 0 Then
        clDados.Add CStr(!Data)
        clDados.Add CStr(!Vendedor)
     End If
End With
 
Set ConsultaDadosVenda = clDados

Exit Function
kdkfjdk:
MsgBox Err.Description
End Function
Function ConsultaItensOrc(nCodigo As Double) As ADODB.Recordset
On Error GoTo skdjskj

 

Set ConsultaItensOrc = cnConexaoUniversal.Execute("select cp.Codigo,cp.Nome,ig.Cor,ig.Tamanho,  (io.ComissaoVendedor /io.Liquido )*100 PercComissao, io.idunico " & _
"        from Itensorc io " & _
"        inner Join DadosOrc do " & _
"            on Do.Codigo=io.Codigo " & _
"        Inner join Itensgradeproduto ig " & _
"            on ig.chaveunica=io.codprod " & _
"        Inner Join Cadproduto cp " & _
"            on Cp.Chaveunica=Ig.Codigo " & _
"    where do.recebido='S' " & _
"     and do.Codigo= " & nCodigo & _
"    order by io.idunico")

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Sub LimpaCampos()

Set dbgItensOrc.DataSource = Nothing
dbgItensOrc.Refresh
txtVendedor = ""
txtData = ""
          
End Sub
Private Sub txtNumeroVenda_LostFocus()
On Error GoTo dkskjd
    If IsNumeric(txtNumeroVenda) Then
       Dim clDados As New Collection
       Set clDados = ConsultaDadosVenda(txtNumeroVenda)
       If clDados.Count > 0 Then
          Set dbgItensOrc.DataSource = ConsultaItensOrc(txtNumeroVenda)
          txtData = clDados(1)
          txtVendedor = clDados(2)
       Else
          LimpaCampos
          MsgBox "Venda não Localizada !!!", vbInformation, Me.Caption
          txtNumeroVenda.SetFocus
       End If
       
    End If
Exit Sub
dkskjd:
MsgBox Err.Description
End Sub
Function AlteraComissao(nIdItensorc As Double, nPercentual As Currency) As Boolean
On Error GoTo kdskj
Dim bRetorno As Boolean
cnConexaoUniversal.BeginTrans

bRetorno = AlteraComissao_SQL(nIdItensorc, nPercentual)

If bRetorno Then
   cnConexaoUniversal.CommitTrans
Else
   cnConexaoUniversal.RollbackTrans
End If

AlteraComissao = bRetorno

Exit Function
kdskj:
MsgBox Err.Description
End Function

Function AlteraComissao_SQL(nIdItensorc As Double, nPercentual As Currency) As Boolean
On Error GoTo kdskj

 
cnConexaoUniversal.Execute "update itensorc set ComissaoVendedor=Liquido * " & Replace(CStr(Round2(nPercentual / 100, 2)), ",", ".") & " where idUnico=" & nIdItensorc

AlteraComissao_SQL = True

Exit Function
kdskj:
MsgBox Err.Description
End Function

