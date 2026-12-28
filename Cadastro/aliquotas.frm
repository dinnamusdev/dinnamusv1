VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form Aliquotas 
   Caption         =   "Aliquotas de ICMS"
   ClientHeight    =   3945
   ClientLeft      =   4515
   ClientTop       =   3045
   ClientWidth     =   6825
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6825
   Begin TabDlg.SSTab SSTab1 
      Height          =   3840
      Left            =   -15
      TabIndex        =   0
      Top             =   60
      Width           =   6780
      _ExtentX        =   11959
      _ExtentY        =   6773
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Aliquotas"
      TabPicture(0)   =   "aliquotas.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Label1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "DataGrid1"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdClose"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cmdDelete"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cmdUpdate"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "cmdAdd"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      TabCaption(1)   =   "Aliquotas UF"
      TabPicture(1)   =   "aliquotas.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "DataGrid2"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "List_Uf"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Novo - F2"
         Height          =   645
         Left            =   -69570
         Picture         =   "aliquotas.frx":0038
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   630
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   645
         Left            =   -69570
         Picture         =   "aliquotas.frx":013A
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1350
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   645
         Left            =   -69570
         Picture         =   "aliquotas.frx":023C
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   2070
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   645
         Left            =   -69570
         Picture         =   "aliquotas.frx":033E
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   2790
         Width           =   1095
      End
      Begin MSDataListLib.DataList List_Uf 
         Height          =   840
         Left            =   4800
         TabIndex        =   3
         Top             =   960
         Visible         =   0   'False
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   1482
         _Version        =   393216
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "aliquotas.frx":0780
         Height          =   3045
         Left            =   -74850
         TabIndex        =   1
         Top             =   540
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   5371
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         AllowAddNew     =   -1  'True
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
            Caption         =   "Código"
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
            DataField       =   "icms"
            Caption         =   "% do Aliquota de ICMS"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#.##0,00"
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
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   3030,236
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DataGrid2 
         Bindings        =   "aliquotas.frx":0795
         Height          =   3120
         Left            =   120
         TabIndex        =   2
         Top             =   510
         Width           =   6495
         _ExtentX        =   11456
         _ExtentY        =   5503
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         AllowAddNew     =   -1  'True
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
            DataField       =   "CodigoAliquota"
            Caption         =   "Código Aliq"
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
            DataField       =   "percentual"
            Caption         =   "% ICMS vendas para UF"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "icms_do_estado"
            Caption         =   "% ICMS Interno da UF"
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
            DataField       =   "uf"
            Caption         =   "UF"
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
            DataField       =   "fcp"
            Caption         =   "FCP"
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
               ColumnAllowSizing=   -1  'True
               Locked          =   -1  'True
               ColumnWidth     =   555,024
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   1904,882
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1920,189
            EndProperty
            BeginProperty Column03 
               Button          =   -1  'True
               Locked          =   -1  'True
               ColumnWidth     =   840,189
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   764,787
            EndProperty
         EndProperty
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   3345
         Left            =   -69630
         TabIndex        =   8
         Top             =   390
         Width           =   1230
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   15
      Top             =   840
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      RecordSource    =   "select * from aliquotas"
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
Attribute VB_Name = "Aliquotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private AdoAliquotasUF As New ADODB.Recordset
Private dDao As New DAO_DinnamuS.conexao
Private Sub cmdAdd_Click()
On Error GoTo AddErr
With Adodc1.Recordset
     If .RecordCount = 0 Then
        cCodigo = 1
     Else
        .MoveLast
        cCodigo = !codigo + 1
     End If
     .AddNew
     !codigo = GerarNovoCodigoTabela(Adodc1.ConnectionString, "aliquotas")
     !chaveprimaria = GerarNovoCodigoTabela(Adodc1.ConnectionString, "aliquotas")
     .Update
End With
  Exit Sub
AddErr:
  MsgBox Err.Description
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
On Error GoTo DeleteErr
   With Adodc1.Recordset
                 If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
                    nRet = MsgBox("Confirma exclusão da aliquota ?", vbYesNo, "Aliquotas de ICMS")
                    If nRet = 6 Then
                      .Delete
                      If .AbsolutePosition <> .RecordCount Then
                      .MoveNext
                      End If
                    End If
                 End If
            End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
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
On Error GoTo UpdateErr

    With Adodc1.Recordset
                 If .AbsolutePosition > 0 Then
                     .Update
                 End If
            End With
  Exit Sub
UpdateErr:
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

Private Sub DataGrid2_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo DFKJFDKJ

    With AdoAliquotasUF
        If ColIndex = 3 And .AbsolutePosition > 0 Then
            List_Uf.Top = 230 + DataGrid2.Top + (230 * DataGrid2.Row)
            List_Uf.Left = DataGrid2.Left + DataGrid2.Columns(3).Left
            List_Uf.Visible = True
            List_Uf.SetFocus
        End If
    End With

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid2_GotFocus()
On Error GoTo sdksjdk

With Adodc1.Recordset
     If .AbsolutePosition > 0 Then
        If AdoAliquotasUF.RecordCount = 0 Then
            AdoAliquotasUF.AddNew
            
            AdoAliquotasUF.Fields("id").Value = GerarNovoCodigoTabela(AdoAliquotasUF.ActiveConnection, "aliquotas_uf")
            AdoAliquotasUF.Fields("CodigoAliquota").Value = Adodc1.Recordset.Fields("codigo").Value
            AdoAliquotasUF.UpdateBatch adAffectAllChapters
            Set DataGrid2.DataSource = AdoAliquotasUF
        End If
     End If
End With

Exit Sub
sdksjdk:
MsgBox Err.Description


End Sub

Private Sub DataGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyDown And Shift = 4 Then
    DataGrid2_ButtonClick 2
End If
End Sub

Private Sub DataGrid2_OnAddNew()
On Error GoTo sdksjdk

With Adodc1.Recordset
     If .AbsolutePosition > 0 Then
        AdoAliquotasUF.Fields("CodigoAliquota").Value = .Fields("codigo").Value
        AdoAliquotasUF.Fields("id").Value = GerarNovoCodigoTabela(AdoAliquotasUF.ActiveConnection, "aliquotas_uf")
        AdoAliquotasUF.UpdateBatch adAffectAllChapters
     End If
End With

Exit Sub
sdksjdk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    SSTab1.Tab = 0
    Set List_Uf.RowSource = dDao.GerarResultSet("select codigo,nome from cep_uf order by nome")
    List_Uf.ListField = "nome"
    
    
End Sub

Private Sub Form_Load()
dDao.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDao.FechaConexaoUniversal , True
End Sub

Private Sub List_Uf_DblClick()
List_Uf_KeyDown 13, 0
End Sub

Private Sub List_Uf_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo skdjsk

If KeyCode = 13 Then
    List_Uf.Visible = False
    With AdoAliquotasUF
         If .AbsolutePosition > 0 Then
            .Fields("UF").Value = List_Uf
            .UpdateBatch adAffectAllChapters
         End If
    End With
    DataGrid2.SetFocus
End If

Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

Private Sub List_Uf_LostFocus()
List_Uf.Visible = False
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo skjsdkj

If Adodc1.Recordset.AbsolutePosition > 0 Then
   Set AdoAliquotasUF = dDao.Gerar_ResultSet_Editaval("select * from aliquotas_uf where CodigoAliquota=" & Adodc1.Recordset.Fields("codigo").Value, adOpenStatic, adLockOptimistic)
   
Else
   Set AdoAliquotasUF = dDao.Gerar_ResultSet_Editaval("select * from aliquotas_uf where CodigoAliquota is null", adOpenStatic, adLockOptimistic)
End If

Set DataGrid2.DataSource = AdoAliquotasUF

Exit Sub
skjsdkj:
MsgBox Err.Description
End Sub

