VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaMovEst 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta Movimentação de Estoque"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9675
   Icon            =   "ConsultaMovEst.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   9675
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDuplicar 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Duplicar"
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
      Left            =   7155
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   4590
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - Esc"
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
      Left            =   8355
      Picture         =   "ConsultaMovEst.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   4590
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Selecionar"
      Height          =   765
      Left            =   5970
      Picture         =   "ConsultaMovEst.frx":28FC
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4590
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Periodo de Consulta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1065
      Left            =   3195
      TabIndex        =   3
      Top             =   4380
      Width           =   2490
      Begin MSMask.MaskEdBox Datai 
         Height          =   360
         Left            =   645
         TabIndex        =   5
         Top             =   270
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   635
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox Dataf 
         Height          =   360
         Left            =   645
         TabIndex        =   7
         Top             =   645
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   635
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         BackColor       =   &H00DDECEE&
         Caption         =   "À"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   165
         TabIndex        =   6
         Top             =   735
         Width           =   450
      End
      Begin VB.Label Label1 
         BackColor       =   &H00DDECEE&
         Caption         =   "De"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   165
         TabIndex        =   4
         Top             =   345
         Width           =   450
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ConsultaMovEst.frx":3522
      Height          =   1830
      Left            =   90
      TabIndex        =   2
      Top             =   375
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   3228
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12648447
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   24
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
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
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "nomemov"
         Caption         =   "Movimentação"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "hh:mm:ss"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "tipomov"
         Caption         =   "Tipo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "data"
         Caption         =   "Data"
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
      BeginProperty Column04 
         DataField       =   "feito"
         Caption         =   "Efetivado"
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
         AllowRowSizing  =   -1  'True
         AllowSizing     =   -1  'True
         BeginProperty Column00 
            ColumnWidth     =   3614,74
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1530,142
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2115,213
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   900,284
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Nome da Movimentação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1095
      Left            =   60
      TabIndex        =   0
      Top             =   4365
      Width           =   2910
      Begin VB.TextBox Text1 
         Height          =   405
         Left            =   210
         TabIndex        =   1
         Top             =   420
         Width           =   2490
      End
   End
   Begin MSDataGridLib.DataGrid dbgDetails 
      Bindings        =   "ConsultaMovEst.frx":3537
      Height          =   1995
      Left            =   75
      TabIndex        =   13
      Top             =   2295
      Width           =   9465
      _ExtentX        =   16695
      _ExtentY        =   3519
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   12648447
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Small Fonts"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Descrição"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "hh:mm:ss"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "quantidade"
         Caption         =   "Quantidade"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "dd/MM/yyyy"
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
         AllowRowSizing  =   -1  'True
         AllowSizing     =   -1  'True
         BeginProperty Column00 
            ColumnWidth     =   7455,119
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            ColumnWidth     =   1244,976
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Produtos da Movimentação"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   105
      TabIndex        =   11
      Top             =   120
      Width           =   9490
   End
   Begin VB.Label Label7 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   945
      Left            =   5835
      TabIndex        =   10
      Top             =   4485
      Width           =   3735
   End
End
Attribute VB_Name = "ConsultaMovEst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim dDaocnx As New DAO_DinnamuS.conexao
Private Sub cmdDuplicar_Click()
On Error GoTo skdjsk

 Dim rstTmp As ADODB.Recordset
 
 Set rstTmp = DataGrid1.DataSource

If rstTmp.AbsolutePosition > 0 Then
    frmDuplicarMov.codigomovorigem = rstTmp.Fields("codigo").Value
    frmDuplicarMov.Show 1
Else
     MsgBox "Não existem movimentação selecionada", vbInformation, "Escolha de Movimentação"
End If





Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()
            Unload Me
End Sub

Private Sub Command2_Click()
On Error GoTo SDKJDFKJ
 Dim rstTmp As ADODB.Recordset
 
 Set rstTmp = DataGrid1.DataSource


            If rstTmp.AbsolutePosition > 0 Then
               MovProdEst.ret = rstTmp.Fields("codigo").Value
               Unload Me
            Else
                 MsgBox "Não existem movimentação selecionada", vbInformation, "Escolha de Movimentação"
                 
            End If
Exit Sub
SDKJDFKJ:
MsgBox Err.Description
Resume Next
            
End Sub

Private Sub DBGrid1_DblClick()
Command1_Click
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Command2_Click
            End If
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = 13 Then
    Command2_Click
 End If
 If KeyCode = 27 Then
     Unload Me
 End If
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
 End If
End Sub

Private Sub dataf_GotFocus()
Dataf.SelStart = 0
Dataf.SelLength = Len(Dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command2.SetFocus
End If
End Sub

Private Sub dataf_LostFocus()
On Error GoTo sjkdfkjsd


If IsDate(Datai) And IsDate(Dataf) Then
    Dim rstTmp As ADODB.Recordset
    
   Set rstTmp = dDaocnx.GerarResultSet("SELECT * FROM DADOSMOVIESTOQUE WHERE FEITO='S'  and  data>='" & Format(Datai, "m/d/yy") & "' and  data<='" & Format(Dataf, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo)
   Set DataGrid1.DataSource = rstTmp
   DataGrid1.SetFocus
Else
   MsgBox "Informe datas válidas", vbInformation, "Datas Incorretas"
   Datai.SetFocus
End If

Exit Sub
sjkdfkjsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    KeyAscii = 0
    Command2.SetFocus
End If
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjsk

Dim rstTmp As ADODB.Recordset

Set rstTmp = DataGrid1.DataSource

If rstTmp.AbsolutePosition > 0 Then
   Set dbgDetails.DataSource = dDaocnx.GerarResultSet("select cp.nome descricao, ime.quantidade, ime.preco,ime.total " & _
    "from itensmovestoque ime, cadproduto cp, itensgradeproduto ig " & _
    "where cp.chaveunica=ig.codigo and ig.chaveunica=ime.codprod and ime.codigo=" & rstTmp.Fields("codigo").Value)
End If




Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub datai_GotFocus()
Datai.SelStart = 0
Datai.SelLength = Len(Datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Dataf.SetFocus
End If
End Sub

Private Sub Form_Activate()
Text1.SetFocus
Dim rstTmp As ADODB.Recordset
Set rstTmp = dDaocnx.GerarResultSet("SELECT * FROM DadosMoviEstoque WHERE FEITO in ('S','N')  and  data='" & Format(Date, "m/d/yy") & "' and loja=" & Form1.lojaAtual.Recordset!codigo)
Set DataGrid1.DataSource = rstTmp


If rstTmp.RecordCount = 0 Then
   Datai.SetFocus
End If

End Sub

Private Sub Form_Load()
On Error GoTo kjfdkjfkd

dDaocnx.AbrirConexaoUniversal True


Exit Sub
kjfdkjfkd:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaocnx.FechaConexaoUniversal , True
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
   
            
            If KeyAscii = 27 Then
               Unload Me
            End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode >= 32 Then
   If Len(Trim(Text1)) > 0 Then
      
      Set DataGrid1.DataSource = dDaocnx.GerarResultSet("SELECT * FROM DadosMoviEstoque WHERE FEITO='S'  and  nomemov like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!codigo)
      
   End If
End If
  
               
              
            
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               DataGrid1.SetFocus
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
            End If
End Sub
