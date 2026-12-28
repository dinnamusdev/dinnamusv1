VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaProdutos 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Form3"
   ClientHeight    =   5910
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11580
   LinkTopic       =   "Form3"
   ScaleHeight     =   5910
   ScaleWidth      =   11580
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      Height          =   360
      Left            =   75
      TabIndex        =   2
      Top             =   5445
      Width           =   5430
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "ConsultaProdutos.frx":0000
      Height          =   5550
      Left            =   5535
      TabIndex        =   0
      Top             =   285
      Width           =   5955
      _ExtentX        =   10504
      _ExtentY        =   9790
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14941951
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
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
         DataField       =   ""
         Caption         =   ""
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
         DataField       =   ""
         Caption         =   ""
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "ConsultaProdutos.frx":001D
      Height          =   5130
      Left            =   60
      TabIndex        =   1
      Top             =   285
      Width           =   5475
      _ExtentX        =   9657
      _ExtentY        =   9049
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14941951
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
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
         Caption         =   "Cod."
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
         DataField       =   "loja"
         Caption         =   "U.V."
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
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3330,142
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   659,906
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc data10 
      Height          =   330
      Left            =   1140
      Top             =   1545
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null order by nome"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   1575
      Top             =   2235
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox chaveidprod 
      DataField       =   "Codigo"
      DataSource      =   "data10"
      Height          =   300
      Left            =   1830
      TabIndex        =   4
      Top             =   1800
      Visible         =   0   'False
      Width           =   900
   End
   Begin VB.TextBox Parada 
      Height          =   465
      Left            =   705
      TabIndex        =   5
      Text            =   "Text2"
      Top             =   2940
      Width           =   660
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Caption         =   "Consulta Produtos Cadastrados"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   75
      TabIndex        =   3
      Top             =   60
      Width           =   11400
   End
End
Attribute VB_Name = "ConsultaProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nTipoBusca As Integer
Public nCodigoProduto As Long
Public nContador As Integer
Public cNomeProduto As String
Public nLojaProduto As Integer
Public bLimpaBufferTeclado As Boolean

Private Sub DBGRID5_KeyPress(KeyAscii As Integer)
On Error GoTo SKDJSDKS

If KeyAscii = 13 Then
        KeyAscii = 0
        Text1_KeyUp 13, 0
        KeyAscii = 0
ElseIf KeyAscii = 27 Then
        Me.Hide
    
End If


Exit Sub
SKDJSDKS:
MsgBox Err.Description
Resume Next
End Sub
Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
   
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 If KeyCode = vbKeyRight Then
    
    If DBGRID5.Col = 2 And tabeladegrades.Recordset.AbsolutePosition > 0 Then
        
       gradedeprodutos.SetFocus
    End If
End If
             
 If KeyCode = 27 And saidagrade = 0 Then
     Me.Hide
     
     Exit Sub
 Else
     saidagrade = 0
 End If
 
End Sub


Private Sub Form_Activate()
On Error Resume Next

bLimpaBufferTeclado = False

If nTipoBusca = 1 Then
   ConsultaProdutoPorCodigo nCodigoProduto, nLojaProduto
Else
   Text1 = cNomeProduto
   Text1_KeyUp 32, 0
End If
AjustaGrid
data10.Refresh
Parada.SetFocus
Text1.SetFocus
SendKeys "{end}"

End Sub
Sub AjustaGrid()
On Error GoTo sdjskdjs

    gradedeprodutos.Columns(0).Visible = False
    gradedeprodutos.Columns(1).Visible = False
    gradedeprodutos.Columns(2).Visible = False
    gradedeprodutos.Columns(3).Visible = False
    gradedeprodutos.Columns(4).Width = 1200
    gradedeprodutos.Columns(5).Width = 1000
    gradedeprodutos.Columns(6).Width = 1200
    gradedeprodutos.Columns(7).Width = 1200
    gradedeprodutos.Columns(6).NumberFormat = "0.00 "
    gradedeprodutos.Columns(6).Alignment = dbgRight
    
    gradedeprodutos.Visible = True
     
     
     
 
    
Exit Sub
sdjskdjs:
MsgBox Err.Description
Resume Next

End Sub
Sub ConsultaProdutoPorCodigo(nCodigo As Long, nLojaAtual As Integer)
On Error GoTo fjkdskdj



    data10.RecordSource = "select * from cadproduto where loja=" & nLojaAtual & " and codigo=" & nCodigo
    data10.Refresh
    With data10.Recordset
         If .RecordCount = 0 Then
            MsgBox "Produto não localizado no cadastro", vbInformation, "Cadastro de Produtos"
            Exit Sub
         End If
         tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(AtendimentoServicos.TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & nLojaAtual
         tabeladegrades.Refresh
          
          Exit Sub
    End With

Exit Sub
fjkdskdj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Form_Load()
bLimpaBufferTeclado = False
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   KeyAscii = 0
   Text1_KeyUp 13, 0
End If
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next
   If KeyCode = 27 Then
      Me.Hide
      Exit Sub
   End If
 
   If KeyCode = vbKeyLeft Then
      If DBGRID5.Visible = True Then
         DBGRID5.SetFocus
         Exit Sub
      End If
   End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo ErroText1Press


Exit Sub
ErroText1Press:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eororj
If KeyCode = 13 Then
   
  If Not bLimpaBufferTeclado Then
    bLimpaBufferTeclado = True
    Exit Sub
  End If
  If tabeladegrades.Recordset.AbsolutePosition = 0 Or tabeladegrades.Recordset.RecordCount = 0 Then
     Exit Sub
  End If
  Dim bFracionado As Boolean
  With AtendimentoServicos.DATA1.Recordset
       If IsNull(tabeladegrades.Recordset!Venda) Then
          nPrecoVenda = 0
       Else
          nPrecoVenda = tabeladegrades.Recordset!Venda
       End If
       .Update
       bFracionado = IIf(Not IsNull(data10.Recordset!francionado), data10.Recordset!francionado, False)
       !Codigo = AtendimentoServicos.txtFields(0)
       !CODITEM = tabeladegrades.Recordset!chaveunica
       !codmov = IIf(bFracionado, "Fracionado", "")
       !descricao = Trim(data10.Recordset!nome & "  " & IIf(IsNull(tabeladegrades.Recordset!COR), "", tabeladegrades.Recordset!COR) & "  " & IIf(IsNull(tabeladegrades.Recordset!tamanho), "", tabeladegrades.Recordset!tamanho))
       !quantidade = 1
       !Preco = Round(nPrecoVenda, 2)
       !descp = 0
       !descv = 0
       !CUSTO = IIf(IsNull(data10.Recordset!ULTIMOPRECO), 0, data10.Recordset!ULTIMOPRECO)
       !Precooriginal = Round(nPrecoVenda, 2)
       !Total = Round(nPrecoVenda, 2)
       !Situacao = "Estoque Pendente"
       cCodMerc = ""
       If IsNull(tabeladegrades.Recordset!codbarraint) = False Then
          cCodMerc = tabeladegrades.Recordset!codbarraint
       End If
       If IsNull(tabeladegrades.Recordset!Referencia) = False Then
          cCodMerc = tabeladegrades.Recordset!Referencia
       End If
       .Update
       KeyAscii = 0
       AtendimentoServicos.SomaItens (1)
       AtendimentoServicos.SomaTotaisFormas
       Me.Hide
       KeyAscii = 0
                 
                 
  End With
End If


    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
       DBGRID5.SetFocus
       Exit Sub
    End If
    If KeyCode = vbKeyRight Then
       gradedeprodutos.SetFocus
    End If
    If KeyCode >= 32 Then
       If Len(Text1) > 0 Then
          data10.RecordSource = "select * from cadproduto where nome like '" & Text1 & "%' and loja=" & nLojaProduto & " order by nome"
          data10.Refresh
          chaveidprod_Change
           
        End If
     End If
     If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
        If KeyCode = vbKeyUp Then
           SendKeys "{up}"
        Else
           SendKeys "{down}"
        End If
        DBGRID5.SetFocus
        Exit Sub
     End If
     If KeyCode = 27 Then
        Me.Hide
        Exit Sub
     End If
 Exit Sub
eororj:
 MsgBox Err.Description
 Resume Next
End Sub

 
Private Sub chaveidprod_Change()
On Error GoTo erkjek
                
If data10.Recordset.AbsolutePosition <= 0 Then Exit Sub

tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(AtendimentoServicos.TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
tabeladegrades.Refresh
 
AjustaGrid

Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
               
End Sub

