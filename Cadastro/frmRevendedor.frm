VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmRevendedor 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Revendedor"
   ClientHeight    =   6435
   ClientLeft      =   4350
   ClientTop       =   2850
   ClientWidth     =   8190
   DrawMode        =   12  'Nop
   Icon            =   "frmRevendedor.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6435
   ScaleWidth      =   8190
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame1 
      ForeColor       =   &H00000000&
      Height          =   4635
      Left            =   90
      TabIndex        =   16
      Top             =   1665
      Width           =   6765
      Begin VB.TextBox txtFields 
         DataField       =   "CPF"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   8
         Left            =   2040
         TabIndex        =   8
         Top             =   3465
         Width           =   1980
      End
      Begin VB.TextBox txtFields 
         DataField       =   "RG"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   7
         Left            =   2040
         TabIndex        =   7
         Top             =   3060
         Width           =   1980
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Telefone"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   6
         Left            =   2040
         TabIndex        =   6
         Top             =   2685
         Width           =   1980
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Cidade"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   5
         Left            =   2040
         TabIndex        =   5
         Top             =   2295
         Width           =   1980
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Bairro"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   4
         Left            =   2040
         TabIndex        =   4
         Top             =   1875
         Width           =   1980
      End
      Begin VB.TextBox txtFields 
         DataField       =   "Endereco"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   3
         Left            =   2040
         TabIndex        =   3
         Top             =   1470
         Width           =   4560
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codigo"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   0
         Left            =   2040
         Locked          =   -1  'True
         TabIndex        =   0
         Top             =   240
         Width           =   1005
      End
      Begin VB.TextBox txtFields 
         DataField       =   "nome"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   1
         Left            =   2040
         TabIndex        =   1
         Top             =   675
         Width           =   4560
      End
      Begin VB.TextBox txtFields 
         DataField       =   "comissao"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   2
         Left            =   2040
         TabIndex        =   2
         Top             =   1095
         Width           =   1050
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CPF"
         Height          =   195
         Index           =   8
         Left            =   90
         TabIndex        =   25
         Top             =   3510
         Width           =   300
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RG"
         Height          =   195
         Index           =   7
         Left            =   105
         TabIndex        =   24
         Top             =   3105
         Width           =   240
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Telefone"
         Height          =   195
         Index           =   6
         Left            =   105
         TabIndex        =   23
         Top             =   2730
         Width           =   630
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cidade"
         Height          =   195
         Index           =   5
         Left            =   105
         TabIndex        =   22
         Top             =   2325
         Width           =   495
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bairro"
         Height          =   195
         Index           =   4
         Left            =   105
         TabIndex        =   21
         Top             =   1905
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Endereço"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   20
         Top             =   1500
         Width           =   690
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   540
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   18
         Top             =   675
         Width           =   465
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "% Comissão:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   17
         Top             =   1110
         Width           =   885
      End
   End
   Begin VB.Frame Frame3 
      Height          =   6255
      Left            =   6915
      TabIndex        =   14
      Top             =   75
      Width           =   1335
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   100
         Picture         =   "frmRevendedor.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   5175
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   100
         Picture         =   "frmRevendedor.frx":28FC
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   3570
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   100
         Picture         =   "frmRevendedor.frx":3572
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1965
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Novo - F2"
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
         Left            =   120
         Picture         =   "frmRevendedor.frx":3FE6
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   6060
         Left            =   45
         TabIndex        =   15
         Top             =   120
         Width           =   1260
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmRevendedor.frx":4BA5
      Height          =   1485
      Left            =   75
      TabIndex        =   9
      Top             =   90
      Width           =   6765
      _ExtentX        =   11933
      _ExtentY        =   2619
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5504,882
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   4020
      Top             =   1140
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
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
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from revendedor WHERE CODIGO=NULL"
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
End
Attribute VB_Name = "frmRevendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDao As New DAO_DinnamuS.conexao

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
            
                
End Sub

Private Sub chkFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo askdjask
            'cAtual = datPrimaryRs.RecordSource
            'datPrimaryRs.RecordSource = "select max(cast(codigo as int)) as nMaiorVendedor from vendedor WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
            'datPrimaryRs.Refresh
           '
            nCodigoMaior = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "revendedor")
            'datPrimaryRs.RecordSource = cAtual
            'datPrimaryRs.Refresh
            
            With datPrimaryRs.Recordset
              
                 .AddNew
                 !Codigo = nCodigoMaior
                 !chaveunica = !Codigo
                 !LOJA = Form1.lojaAtual.Recordset!Codigo
                 
                 txtFields(0).SetFocus
                 .Update
            End With
            
            
            
Exit Sub
askdjask:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
       cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
           cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
           cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
           cmdClose_Click
    End If
End Sub


Private Sub cmdClose_Click()
       Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo KKFJDKJ
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    nRet = MsgBox("Confirma exclusão do revendedor", vbYesNo, "Vendedores")
                    If nRet = 6 Then
                        
                      .Delete
                      .MoveNext
                      txtFields(0) = ""
                    End If
                 End If
            End With
            
            datPrimaryRs.Refresh
            
Exit Sub
KKFJDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub



Private Sub cmdUpdate_Click()
On Error GoTo DFKDFJK

    datPrimaryRs.Recordset.UpdateBatch adAffectAllChapters
    With datPrimaryRs.Recordset
        .MoveNext
        .MovePrevious
    End With
    
                     
    'txtFields(5).Text = ""
    'txtFields(6).Text = ""
Exit Sub
DFKDFJK:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub datPrimaryRs_Reposition()
             datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command1_Click()

End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
'AtualizarFrameFaixa
End Sub


Private Sub Form_Activate()
On Error GoTo DFKJFDKJ

nRet = VerificaAcesso("frmVendedor")

If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If


datPrimaryRs.RecordSource = "SELECT * FROM REVENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
datPrimaryRs.Refresh

'SSTab1.Tab = 0

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
dDao.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
  dDao.FechaConexaoUniversal , True
  Screen.MousePointer = vbDefault
End Sub



Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo dkjsk



Exit Sub
dkjsk:
MsgBox Err.Description
End Sub



Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub


