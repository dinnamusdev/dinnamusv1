VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form SeleMovEst 
   BackColor       =   &H80000006&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consulta de Mercadorias em estoque"
   ClientHeight    =   5700
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11970
   Icon            =   "SeleMovEst.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5700
   ScaleWidth      =   11970
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid dbgLotes 
      Height          =   1995
      Left            =   6660
      TabIndex        =   9
      Top             =   1680
      Visible         =   0   'False
      Width           =   5220
      _ExtentX        =   9208
      _ExtentY        =   3519
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "idLote"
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
         DataField       =   "DataFabricacao"
         Caption         =   "Fabricação"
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
         DataField       =   "DataValidade"
         Caption         =   "Validade"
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
         DataField       =   "qtUnidadeProduto"
         Caption         =   "Estoque"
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
            DividerStyle    =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1230,236
         EndProperty
         BeginProperty Column02 
            DividerStyle    =   1
            ColumnWidth     =   1230,236
         EndProperty
         BeginProperty Column03 
            DividerStyle    =   1
            ColumnWidth     =   870,236
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid Gradedeprodutos 
      Bindings        =   "SeleMovEst.frx":1CFA
      Height          =   3555
      Left            =   6660
      TabIndex        =   4
      Top             =   120
      Width           =   5220
      _ExtentX        =   9208
      _ExtentY        =   6271
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "cor"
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
      BeginProperty Column01 
         DataField       =   "tamanho"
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
      BeginProperty Column02 
         DataField       =   "estoqueinicial"
         Caption         =   "Estoque"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   959,811
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   14,74
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   2534,74
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "SeleMovEst.frx":1D17
      Height          =   5010
      Left            =   75
      TabIndex        =   3
      Top             =   120
      Width           =   6600
      _ExtentX        =   11642
      _ExtentY        =   8837
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   5100,095
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   390
      Left            =   720
      Top             =   2160
      Visible         =   0   'False
      Width           =   2685
      _ExtentX        =   4736
      _ExtentY        =   688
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto WHERE CODIGO = NULL order by nome"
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
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   8040
      Top             =   2880
   End
   Begin VB.TextBox Text1 
      Height          =   345
      Left            =   1815
      TabIndex        =   1
      Top             =   5280
      Width           =   2115
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Selecionar Produto"
      Height          =   360
      Left            =   3990
      TabIndex        =   0
      Top             =   5280
      Width           =   1890
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   390
      Left            =   5145
      Top             =   1560
      Visible         =   0   'False
      Width           =   2685
      _ExtentX        =   4736
      _ExtentY        =   688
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto WHERE CODIGO=NULL"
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
   Begin VB.TextBox naofaz 
      Height          =   495
      Left            =   6360
      TabIndex        =   6
      Text            =   "S"
      Top             =   1920
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.TextBox tipo 
      Height          =   495
      Left            =   1095
      TabIndex        =   7
      Text            =   "M"
      Top             =   1005
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.TextBox chaveid 
      DataField       =   "chaveunica"
      DataSource      =   "datPrimaryrs"
      Height          =   345
      Left            =   1230
      TabIndex        =   5
      Top             =   1260
      Visible         =   0   'False
      Width           =   2115
   End
   Begin MSAdodcLib.Adodc AdoConsulta 
      Height          =   390
      Left            =   3150
      Top             =   2670
      Visible         =   0   'False
      Width           =   2685
      _ExtentX        =   4736
      _ExtentY        =   688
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto WHERE CODIGO=NULL"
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
   Begin MSDataGridLib.DataGrid dbgLocalEstoque 
      Bindings        =   "SeleMovEst.frx":1D32
      Height          =   1470
      Left            =   6660
      TabIndex        =   10
      Top             =   3660
      Width           =   5220
      _ExtentX        =   9208
      _ExtentY        =   2593
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "NomeFilial"
         Caption         =   "Local"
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
         DataField       =   "Estoque"
         Caption         =   "Estoque"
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
            DividerStyle    =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   3209,953
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1230,236
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdEstoque 
      Caption         =   "Estoque &Filiais"
      Height          =   360
      Left            =   6840
      TabIndex        =   8
      Top             =   4725
      Width           =   1890
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Procurar Descrição"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   90
      TabIndex        =   2
      Top             =   5325
      Width           =   1875
   End
End
Attribute VB_Name = "SeleMovEst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public dDaoDinnamus As New DAO_DinnamuS.conexao
Public bIgnoraActiveForm As Boolean
Public nRegAtualGrid As Integer
Public NumRegSele As Currency
Public naoletecla  As Integer
Public FormConsulta As String
Public FormTabela As String
Public vResultado As String
Private Sub cmdEstoque_Click()
On Error GoTo aksdjksaj
        If datPrimaryRs.Recordset.AbsolutePosition > 0 And tabeladegrades.Recordset.AbsolutePosition > 0 Then
           nRegAtualGrid = datPrimaryRs.Recordset.AbsolutePosition
           bIgnoraActiveForm = True
           ResumoEstoqueFilial.txtProduto = datPrimaryRs.Recordset!Nome
           ResumoEstoqueFilial.nCodigoProduto = tabeladegrades.Recordset!CHAVEUNICA
           ResumoEstoqueFilial.Show 1
           Text1.SetFocus
            
        End If
        
Exit Sub
aksdjksaj:
MsgBox Err.Description
End Sub

Private Sub chaveid_Change()
On Error GoTo eorork
    tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(chaveid)
    tabeladegrades.Refresh
Exit Sub
eorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo rorork
        
If FormConsulta = "MovEstoque" Then
    If tabeladegrades.Recordset.AbsolutePosition > 0 Then
    
    
        If tipo = "T" Then
           Dim bAcrescentaAoItemExistente  As Boolean
           If Not Transferencia.opTrx1(1).Value And Not Transferencia.opTrx1(3).Value Then
            If IIf(IsNull(Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia), False, Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia) Then
                 If IsNull(tabeladegrades.Recordset!estoqueinicial) Then
                    MsgBox "O ESTOQUE DO PRODUTO ESTÁ:  " & String(3, vbCrLf) & "ZERADO" & vbCrLf & String(5, "="), vbInformation, "Transferência"
                    Exit Sub
                 Else
                   If (tabeladegrades.Recordset!estoqueinicial) <= 0 Then
                       MsgBox "O ESTOQUE DO PRODUTO ESTÁ: " & String(3, vbCrLf) & "ZERADO" & vbCrLf & String(5, "="), vbInformation, "Transferência"
                       Exit Sub
                   End If
                 End If
            End If
           End If
          If Transferencia.VerSeProdutoJaEstaNoGrid(tabeladegrades.Recordset!CHAVEUNICA) Then
                
                  If MsgBox("O PRODUTO: " & String(2, vbCrLf) & Left(datPrimaryRs.Recordset!Nome, 20) & vbCrLf & String(20, "=") & String(2, vbCrLf) & "JA FOI CADASTRADO NESTA TRANSFERÊNCIA" & String(2, vbCrLf) & "DESEJA ACRESCENTA-LO A QUANTIDADE JA EXISTENTE ? ", vbInformation + vbYesNo) = vbYes Then
                     bAcrescentaAoItemExistente = True
                  Else
                     Exit Sub
                  End If
          End If
    
       If Not Transferencia.opTrx1(3).Value Then
            nQuantEscolhida = InputBox("Informe a quantidade desejada:", "Quantidade em Estoque", "1")
            If Not nQuantEscolhida Like "*#*" Then
               Exit Sub
            End If
       Else
            nQuantEscolhida = 1
       End If
       If nQuantEscolhida <= 0 Then
            Exit Sub
       End If
       If bAcrescentaAoItemExistente Then
          Transferencia.AdicionaMercadoriaAoGRID tabeladegrades.Recordset!CHAVEUNICA, CInt(nQuantEscolhida)
          Exit Sub
       End If
       If Not Transferencia.opTrx1(1).Value And Not Transferencia.opTrx1(3).Value Then
            If IIf(IsNull(Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia), False, Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia) Then
               If (tabeladegrades.Recordset!estoqueinicial) < Val(nQuantEscolhida) And tipo = "T" Then
                  MsgBox "Estoque do produto é " & String(3, vbCrLf) & "INSUFICIENTE" & vbCrLf & String(9, "="), vbInformation, "Transferência"
                  Exit Sub
               End If
            End If
       End If
     End If
        If tipo = "M" Then
           nQuantEscolhida = InputBox("Informe a quantidade desejada:", "Quantidade em Estoque", "1")
            If Not nQuantEscolhida Like "*#*" Then
               Exit Sub
            End If
            If nQuantEscolhida <= 0 Then
                 Exit Sub
            End If
           With MovProdEst.Data1.Recordset
                If NumRegSele > 0 Then
       
                  .AddNew
                Else
                   NumRegSele = 1
                End If
                !Codigo = Val(MovProdEst.txtFields(0))
                !codprod = tabeladegrades.Recordset!CHAVEUNICA
                !codigopai = datPrimaryRs.Recordset!Codigo
                !codcor = IIf(IsNull(tabeladegrades.Recordset!COR) = True, "", tabeladegrades.Recordset!COR)
                !codtam = IIf(IsNull(tabeladegrades.Recordset!Tamanho) = True, "", tabeladegrades.Recordset!Tamanho)
                !descricao = datPrimaryRs.Recordset!Nome
                !nomemov = MovProdEst.dbcombo1
                !tipomov = MovProdEst.tipome
                !codmov = MovProdEst.txtFields(2)
                !Data = MovProdEst.MaskEdBox1
                !Loja = Form1.lojaAtual.Recordset!Codigo
                !Quantidade = nQuantEscolhida
                !idLote = ""
                If Not dbgLotes.DataSource Is Nothing Then
                   Dim rstLotes As ADODB.Recordset
                   Set rstLotes = dbgLotes.DataSource
                   If rstLotes.AbsolutePosition > 0 Then
                     !idLote = rstLotes!idLote
                   End If
                End If
                !Preco = RetornaPrecoVenda2(tabeladegrades.Recordset!CHAVEUNICA, MovProdEst.tabelaPrecoAtiva)
                !Total = !Preco * nQuantEscolhida
                !ref = tabeladegrades.Recordset!Referencia
                MovProdEst.Data1.Recordset.Update
           End With
        ElseIf tipo = "R" Then
            With ReqMercadorias.Data1.Recordset
                If NumRegSele > 0 Then
                  .AddNew
                Else
                   NumRegSele = 1
                End If
                 !Codigo = Val(ReqMercadorias.txtFields(0))
                 !codprod = tabeladegrades.Recordset!CHAVEUNICA
                 !codigopai = datPrimaryRs.Recordset!Codigo
                 !codcor = IIf(IsNull(tabeladegrades.Recordset!COR) = True, "", tabeladegrades.Recordset!COR)
                 !codtam = IIf(IsNull(tabeladegrades.Recordset!Tamanho) = True, "", tabeladegrades.Recordset!Tamanho)
                 !descricao = datPrimaryRs.Recordset!Nome
                 !Loja = Form1.lojaAtual.Recordset!Codigo
                 !Quantidade = nQuantEscolhida
                 !Preco = RetornaPrecoVenda2(tabeladegrades.Recordset!CHAVEUNICA)
                 !Total = !Preco * nQuantEscolhida
                 !ref = tabeladegrades.Recordset!Referencia
                 ReqMercadorias.Data1.Recordset.Update
            End With
        Else
        
            Dim bIncluirGradeToda As Boolean
            If Transferencia.opTrx1(3).Value Then
                If tabeladegrades.Recordset.RecordCount > 1 Then
                    If MsgBox("Deseja incluir a grade inteira na transferência ?", vbQuestion + vbYesNo) = vbYes Then
                       bIncluirGradeToda = True
                    End If
                End If
            End If
            With Transferencia.Data1.Recordset
               If bIncluirGradeToda Then
                  tabeladegrades.Recordset.MoveFirst
               End If
               nCodigoLinha = tabeladegrades.Recordset.AbsolutePosition - 1
               While Not tabeladegrades.Recordset.EOF
                     If Transferencia.dDaoDinnamus.GerarResultSet("select 1 from itensmovtrans where CodProd=" & tabeladegrades.Recordset!CHAVEUNICA & " and codigo=" & Transferencia.txtFields(0)).RecordCount = 0 Then
                        If NumRegSele > 0 Then
                          .AddNew
                        Else
                           NumRegSele = 1
                        End If
                        !Codigo = Val(Transferencia.txtFields(0))
                        !codprod = tabeladegrades.Recordset!CHAVEUNICA
                        !codigopai = datPrimaryRs.Recordset!Codigo
                        !codcor = IIf(IsNull(tabeladegrades.Recordset!COR) = True, "", tabeladegrades.Recordset!COR)
                        !codtam = IIf(IsNull(tabeladegrades.Recordset!Tamanho) = True, "", tabeladegrades.Recordset!Tamanho)
                        !descricao = datPrimaryRs.Recordset!Nome
                        !Loja = Form1.lojaAtual.Recordset!Codigo
                        !Quantidade = nQuantEscolhida
                        !Preco = RetornaPrecoVenda(tabeladegrades.Recordset!CHAVEUNICA, Transferencia.tabelaPrecoAtiva)
                        !Total = !Preco * nQuantEscolhida
                        !ref = tabeladegrades.Recordset!Referencia
                        Transferencia.Data1.Recordset.Update
                        If Not bIncluirGradeToda Then
                           tabeladegrades.Recordset.MoveLast
                        End If
                        tabeladegrades.Recordset.MoveNext
                     End If
                     
                 Wend
                 tabeladegrades.Recordset.MoveFirst
                 If nCodigoLinha > 0 Then
                    tabeladegrades.Recordset.Move nCodigoLinha
                 End If
            End With
        End If

    End If
ElseIf FormConsulta = "Promoção" Then
    MudarDesconto.codigoproduto = datPrimaryRs.Recordset!Nome
    Unload Me
End If
Exit Sub
rorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub datPrimaryRs_Reposition()
tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo='" & datPrimaryRs.Recordset!Codigo & "'"
tabeladegrades.Refresh
naoletecla = 0
End Sub

Private Sub dbgLotes_KeyPress(KeyAscii As Integer)
DBGrid1_KeyPress KeyAscii
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
    
 If KeyAscii = 13 Then
    KeyAscii = 0
    Command1_Click
 End If
 If KeyAscii = 27 Then
      KeyAscii = 0
     Timer1.enabled = False
     Unload Me
 End If

End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjsk
If KeyCode = vbKeyRight Then
   gradedeprodutos.SetFocus
   Exit Sub
End If
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 Exit Sub
skjsk:
 MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo erorlfk
        If bIgnoraActiveForm Then
           Exit Sub
        Else
           bIgnoraActiveForm = False
        End If
        Dim cCodigo As String
        If FormConsulta = "MovEstoque" Then
            If naofaz = "S" Then
               If tipo = "M" Then
                  If Not IsNumeric(MovProdEst.Data1.Recordset!descricao) Then
                     Text1 = MovProdEst.Data1.Recordset!descricao
                  Else
                     cCodigo = MovProdEst.Data1.Recordset!descricao
                  End If
               ElseIf tipo = "R" Then
                  Text1 = ReqMercadorias.Data1.Recordset!descricao
               Else
                  Text1 = Transferencia.Data1.Recordset!descricao
                  cTabelaPreco = Transferencia.tabelaPrecoAtiva
               End If
            Else
               naofaz = "S"
               datPrimaryRs.RecordSource = "SELECT CHAVEUNICA , CODIGO, NOME, UNIDADE FROM CADPRODUTO WHERE codigo=" & Val(Transferencia.Data1.Recordset!descricao) & " AND LOJA=" & RetornaCodigoLojaMatriz
               datPrimaryRs.Refresh
               Text1.SetFocus
               NumRegSele = 0
               Exit Sub
            End If
        End If
        If Not IsNumeric(cCodigo) Then
           datPrimaryRs.RecordSource = "SELECT CHAVEUNICA , CODIGO, NOME, UNIDADE FROM CADPRODUTO WHERE NOME LIKE '" & Text1 & "%' AND LOJA=" & RetornaCodigoLojaMatriz
        Else
          datPrimaryRs.RecordSource = "SELECT CHAVEUNICA , CODIGO, NOME, UNIDADE FROM CADPRODUTO WHERE codigo='" & cCodigo & "' AND LOJA=" & RetornaCodigoLojaMatriz
        End If
        datPrimaryRs.Refresh
        
        If datPrimaryRs.Recordset.RecordCount > 0 Then
            'tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(MovProdEst.TABELAATIVA) & " WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladegrades.RecordSource = "select * from itensgradeproduto where codigo=" & Val(datPrimaryRs.Recordset!CHAVEUNICA)
            tabeladegrades.Refresh
        End If
        If IsNumeric(cCodigo) Then
           Text1 = datPrimaryRs.Recordset!Nome
        End If
        Text1.SetFocus
        SendKeys "{end}"
        NumRegSele = 0
Exit Sub
erorlfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()

dDaoDinnamus.AbrirConexaoUniversal True

End Sub

Private Sub Form_Unload(Cancel As Integer)
            'If IsNull(MovProdEst.data1.Recordset!descricao) Then
            '   MovProdEst.data1.Recordset.Delete
             '  If MovProdEst.data1.Recordset.RecordCount > 0 Then
             '    MovProdEst.data1.Recordset.MovePrevious
             '  End If
            'End If
dDaoDinnamus.FechaConexaoUniversal , True
Timer1.enabled = False

End Sub

Private Sub gradedeprodutos_DblClick()
            Command1_Click
End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Command1_Click
            End If
End Sub

Private Sub Gradedeprodutos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo kjskdjskj

Dim rstTMp As New ADODB.Recordset
If tabeladegrades.Recordset.AbsolutePosition > 0 Then
Set rstTMp = ConsultaLotesProduto(tabeladegrades.Recordset!CHAVEUNICA)
With rstTMp
     If rstTMp.State = adStateOpen Then
        If .RecordCount > 0 Then
            dbgLotes.Visible = True
            Set dbgLotes.DataSource = rstTMp
            gradedeprodutos.height = 1575
        Else
            Set rstTMp.DataSource = Nothing
            dbgLotes.Visible = False
            gradedeprodutos.height = 3555
        End If
     End If
End With
Else
    Set rstTMp = ConsultaLotesProduto(0)
End If
If tabeladegrades.Recordset.AbsolutePosition > 0 Then
   InicializaGrui_EstoqueFilial_UI (tabeladegrades.Recordset!CHAVEUNICA)
Else
   InicializaGrui_EstoqueFilial_UI (0)
End If

Exit Sub
kjskdjskj:
MsgBox Err.Description
Resume Next
End Sub
 Function ConsultaLotesProduto(nIdProduto As Long) As ADODB.Recordset
 On Error GoTo DKFJDKJ
 
Dim cStringSQL As String
If dDaoDinnamus.GerarResultSet("select 1 from sysobjects where xtype='U' and name='itensgradeproduto_lotes'").RecordCount > 0 Then
    cStringSQL = "select lt.IdLote,lt.DataValidade,lt.DataFabricacao, fb.nome Fabricante , iglp.qtUnidadeProduto from lotes lt " & _
                 " inner join fabricante fb on lt.Fabricante=fb.codigo " & _
                 " inner join itensgradeproduto_lotes iglp on iglp.idLote=lt.idLote where iglp.qtUnidadeProduto > 0 and iglp.idProduto=" & nIdProduto & _
                 " order by lt.DataValidade"
     
    If dDaoDinnamus.GetObjetoConexao.State = 0 Then Form_Load
    If dDaoDinnamus Is Nothing Then dDaoDinnamus = New DAO_DinnamuS.conexao
       
    Set ConsultaLotesProduto = dDaoDinnamus.GerarResultSet(cStringSQL)
 
Else
     Set ConsultaLotesProduto = Nothing
End If
 Exit Function
DKFJDKJ:
 MsgBox Err.Description
 End Function

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyLeft Then
               dbgrid1.SetFocus
            End If
          
            If KeyCode = 27 Then
     Unload Me
 End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                Command1_Click
            End If
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)

On Error GoTo RJKRJK
   If nRegAtualGrid > 0 Then
      datPrimaryRs.Recordset.AbsolutePosition = nRegAtualGrid
      nRegAtualGrid = 0
      Exit Sub
   End If
   If KeyCode = vbKeyRight Then
      gradedeprodutos.SetFocus
      Exit Sub
   End If
   If KeyCode >= 32 Then
      datPrimaryRs.RecordSource = "SELECT CHAVEUNICA , CODIGO, NOME, UNIDADE FROM CADPRODUTO WHERE NOME LIKE '" & Text1 & "%' AND LOJA=" & RetornaCodigoLojaMatriz
      datPrimaryRs.Refresh
   End If
   If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
      dbgrid1.SetFocus
   End If
 If KeyCode = 27 Then
    Timer1.enabled = False
    Unload Me
 End If
Exit Sub
RJKRJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Timer1_Timer()
          '  gradedeprodutos.Refresh
          '  Label3 = ""
End Sub
Function InicializaGrui_EstoqueFilial_UI(nCodigoProduto As Long)
On Error GoTo skdjskjd

Dim cString As String
If dDaoDinnamus.GerarResultSet("select 1 from sysobjects where xtype='U' and name='filial'").RecordCount > 0 Then
cString = "select Filial.NomeFilial,EstoqueFilial.Estoque from EstoqueFilial " & _
            "inner join filial on Filial.CodigoFilial=EstoqueFilial.CodigoFilial" & _
            " where EstoqueFilial.codigoproduto =" & nCodigoProduto
            
Set dbgLocalEstoque.DataSource = dDaoDinnamus.GerarResultSet(cString)
End If

Exit Function
skdjskjd:
MsgBox Err.Description
End Function
