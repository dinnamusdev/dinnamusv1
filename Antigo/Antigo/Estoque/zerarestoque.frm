VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form zerarestoque 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Zerar Estoque"
   ClientHeight    =   4635
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7560
   Icon            =   "zerarestoque.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4635
   ScaleWidth      =   7560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraProdutos 
      BackColor       =   &H00DDECEE&
      Height          =   735
      Left            =   120
      TabIndex        =   8
      Top             =   1320
      Width           =   7335
      Begin VB.TextBox CODSUBGRUPO 
         Height          =   315
         Left            =   4485
         TabIndex        =   10
         Top             =   240
         Width           =   495
      End
      Begin VB.TextBox CODGRUPO 
         Height          =   315
         Left            =   1035
         TabIndex        =   9
         Top             =   240
         Width           =   495
      End
      Begin MSDataListLib.DataCombo grupoatual 
         Bindings        =   "zerarestoque.frx":1CFA
         Height          =   315
         Left            =   1530
         TabIndex        =   11
         Top             =   240
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "zerarestoque.frx":1D0E
         Height          =   315
         Left            =   4995
         TabIndex        =   12
         Top             =   240
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grupo:"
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
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   14
         Top             =   300
         Width           =   585
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub Grupo:"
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
         Height          =   195
         Index           =   4
         Left            =   3480
         TabIndex        =   13
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.Frame fraFornecedor 
      BackColor       =   &H00DDECEE&
      Height          =   735
      Left            =   120
      TabIndex        =   4
      Top             =   2160
      Width           =   5655
      Begin VB.TextBox CODFORN 
         Height          =   315
         Left            =   1080
         TabIndex        =   5
         Top             =   240
         Width           =   495
      End
      Begin MSDataListLib.DataCombo DataCombo2 
         Bindings        =   "zerarestoque.frx":1D25
         Height          =   315
         Left            =   1560
         TabIndex        =   6
         Top             =   240
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor:"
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
         Height          =   195
         Index           =   5
         Left            =   40
         TabIndex        =   7
         Top             =   285
         Width           =   1035
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Andamento do Processo de ZERAR ESTOQUE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   120
      TabIndex        =   2
      Top             =   3720
      Width           =   7290
      Begin MSComctlLib.ProgressBar barra 
         Height          =   345
         Left            =   75
         TabIndex        =   3
         Top             =   300
         Width           =   7140
         _ExtentX        =   12594
         _ExtentY        =   609
         _Version        =   393216
         Appearance      =   1
      End
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Zerar Estoque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   2640
      TabIndex        =   0
      Top             =   3000
      Width           =   2415
   End
   Begin MSAdodcLib.Adodc MovEstoque 
      Height          =   330
      Left            =   480
      Top             =   3960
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
      RecordSource    =   "select * from DadosMoviEstoque  where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensMovEstoque 
      Height          =   330
      Left            =   480
      Top             =   3960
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
      RecordSource    =   "select * from ItensMovEstoque  where codigo=null"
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
   Begin MSAdodcLib.Adodc grade 
      Height          =   330
      Left            =   480
      Top             =   3960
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   330
      Left            =   480
      Top             =   3930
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
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin MSAdodcLib.Adodc subgrupo 
      Height          =   330
      Left            =   1800
      Top             =   3960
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
      RecordSource    =   "SELECT * from subgrupo order by descricao"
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
   Begin MSAdodcLib.Adodc Grupo 
      Height          =   330
      Left            =   3120
      Top             =   4080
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
      RecordSource    =   "SELECT * from grupo where codigo=null"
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
   Begin MSAdodcLib.Adodc fornecedor 
      Height          =   330
      Left            =   4080
      Top             =   4080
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
      RecordSource    =   "SELECT * from fornecedores where codigo=null order by nome"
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
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00DDECEE&
      Caption         =   "O procedimento de zerar o estoque NÃO PODERÁ SER REVERTIDO. Para inicia-lo click no botão abaixo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1080
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   7305
   End
End
Attribute VB_Name = "zerarestoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & Form1.lojaAtual.Recordset!codigo
      fornecedor.Refresh
      With fornecedor.Recordset
           If .RecordCount = 0 Then
              MsgBox "Fornecedor não encontrado", vbInformation, "Consulta aos Fornecedores"
              CODFORN = ""
           Else
              DataCombo2 = !Nome
              codfornreal = !idunico
              Command1.SetFocus
              
           End If
      End With
   Else
      DataCombo2.SetFocus
   End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODSUBGRUPO_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !CHAVEUNICA
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With

Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With Grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !CHAVEUNICA
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With
Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
        CODFORN.SetFocus
    Else
      With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !codigo
                      CODFORN.SetFocus
                   End If
                End If
      End With
    End If
End If
Exit Sub
dfkjfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_LostFocus()
If Len(Trim(DataCombo1)) = 0 Then
    DataCombo1 = "TODOS"
    CODSUBGRUPO = 0
End If
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       Command1.SetFocus
    Else
       fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME='" & DataCombo2 & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
       fornecedor.Refresh
       With fornecedor.Recordset
            If .RecordCount = 0 Then
                MsgBox "Fornecedor não cadastrado", vbInformation, "Consulta aos Fornecedores"
                DataCombo2 = ""
            Else
                CODFORN = !codigo
                codfornreal = !idunico
                Command1.SetFocus
            End If
       End With
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdkj
If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
   fornecedor.Refresh
   Exit Sub
End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_LostFocus()
If Len(Trim(DataCombo2)) = 0 Then
    DataCombo2 = "TODOS"
End If
End Sub


Private Sub grupoatual_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(grupoatual)) = 0 Or Trim(grupoatual) = "TODOS" Then
      grupoatual = "TODOS"
      CODGRUPO = 0
      CODSUBGRUPO.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("DESCRICAO='" & grupoatual & "'")
                If .EOF Then
                   MsgBox "Grupo não encontrado", vbInformation, "Consulta de Grupo"
                   grupoatual = ""
                Else
                   CODGRUPO = !codigo
                   CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub


Private Sub CODSUBGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfgkjdf

If KeyAscii = 13 Then
   If Len(Trim(CODSUBGRUPO)) = 0 Or Val(CODSUBGRUPO) = 0 Then
      DataCombo1.SetFocus
   Else
      With subgrupo.Recordset
               If .RecordCount > 0 Then
                  .MoveFirst
                  .Find ("codigo='" & CODSUBGRUPO & "'")
                  If .EOF Then
                     MsgBox "Sub-Grupo não encontrado", vbInformation, "Consulta do Sub-Grupo"
                     CODSUBGRUPO = ""
                  Else
                    DataCombo1 = !descricao
                    CODFORN.SetFocus
                  End If
               End If
      End With
   End If
End If

Exit Sub
dkjfgkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   If Len(Trim(CODGRUPO)) = 0 Or Val(CODGRUPO) = 0 Then
       grupoatual.SetFocus
   Else
      With Grupo.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODGRUPO) & "'")
                If .EOF Then
                    MsgBox "Grupo não cadastrado", vbInformation, "Consulta de Grupo"
                    CODGRUPO = ""
                Else
                    grupoatual = !descricao
                    CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
    Dim strSQL As String
    MovEstoque.Refresh
    ItensMovEstoque.Refresh
    On Error GoTo skjdskjsdk
     
        With MovEstoque.Recordset ' Registrar movimentação
             .AddNew
             !codmov = "5"
             !nomemov = "Zerar Estoque - (Entrada)"
             !tipomov = "E"
             !Data = Date
             !feito = "S"
             .Update
             nCodZerarEntrada = !codigo
             .AddNew
             !codmov = "6"
             !nomemov = "Zerar Estoque - (Saida)"
             !tipomov = "S"
             !Data = Date
             !feito = "S"
             .Update
             nCodZerarSaida = !codigo
        End With
        If Val(Trim(CODFORN.Text)) <> 0 Then
            strSQL = "select min(itensgradeproduto.codigo) as nMinimo " & _
                     "FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN " & _
                     "forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo INNER JOIN Fornecedores ON forneceproduto.codigoforn = Fornecedores.idunico " & _
                     "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & IIf(Val(CODFORN) = 0, " ", " AND Fornecedores.CODIGO=" & CODFORN)
            grade.RecordSource = strSQL
            grade.Refresh
            nMin = grade.Recordset!nMinimo
            
            strSQL = "select max(itensgradeproduto.codigo) as nMaximo " & _
                     "FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN " & _
                     "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & IIf(Val(CODFORN) = 0, " ", " AND Fornecedores.CODIGO=" & CODFORN)
            grade.RecordSource = strSQL
            grade.Refresh
            nMAx = grade.Recordset!nMaximo
        
            strSQL = "select Count(itensgradeproduto.codigo) as nTotal " & _
                     "FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN " & _
                     "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & IIf(Val(CODFORN) = 0, " ", " AND Fornecedores.CODIGO=" & CODFORN)
            grade.RecordSource = strSQL
            grade.Refresh
            nTotal = grade.Recordset!nTotal
            
        Else
            strSQL = "select min(itensgradeproduto.codigo) as nMinimo FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica " & _
                     "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO)
            grade.RecordSource = strSQL
            grade.Refresh
            nMin = grade.Recordset!nMinimo
            
            strSQL = "select max(itensgradeproduto.codigo) as nMaximo FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica " & _
                     "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO)
            grade.RecordSource = strSQL
            grade.Refresh
            nMAx = grade.Recordset!nMaximo
            
            strSQL = "select Count(itensgradeproduto.codigo) as nTotal FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica " & _
                     "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO)
            grade.RecordSource = strSQL
            grade.Refresh
            nTotal = grade.Recordset!nTotal
        End If
        barra.Min = 1
        barra.Max = nTotal
        nreg = 1
              If Val(Trim(CODFORN.Text)) <> 0 Then
                    strSQL = " SELECT cadproduto.chaveunica AS CheveProd, cadproduto.loja AS LojaProd, cadproduto.Codigo AS codpord, cadproduto.nome, cadproduto.grupo, " & _
                             " cadproduto.subgrupo, Fornecedores.idunico, Fornecedores.CODIGO AS CodFornc, Fornecedores.NOME AS nomeFornec, itensgradeproduto.chaveunica, " & _
                             "itensgradeproduto.codigo, itensgradeproduto.estoqueinicial, itensgradeproduto.loja, itensgradeproduto.precocompra, itensgradeproduto.cor, itensgradeproduto.tamanho " & _
                             "FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica INNER JOIN " & _
                             "forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo INNER JOIN Fornecedores ON forneceproduto.codigoforn = Fornecedores.idunico " & _
                             "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO) & IIf(Val(CODFORN) = 0, " ", " AND Fornecedores.CODIGO=" & CODFORN)
              Else
                    strSQL = " SELECT cadproduto.chaveunica AS CheveProd, cadproduto.loja AS LojaProd, cadproduto.Codigo AS codpord, cadproduto.nome, cadproduto.grupo, cadproduto.subgrupo, itensgradeproduto.chaveunica, " & _
                             "itensgradeproduto.codigo, itensgradeproduto.estoqueinicial, itensgradeproduto.loja, itensgradeproduto.precocompra, itensgradeproduto.cor, itensgradeproduto.tamanho FROM itensgradeproduto INNER JOIN cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica " & _
                             "WHERE itensgradeproduto.loja = " & Form1.lojaAtual.Recordset!codigo & IIf(Val(CODGRUPO) = 0, " ", " AND cadproduto.grupo=" & CODGRUPO) & IIf(Val(CODSUBGRUPO) = 0 Or Val(CODGRUPO) = 0, " ", " AND  cadproduto.subgrupo=" & CODSUBGRUPO)
              End If
              grade.RecordSource = strSQL
              grade.Refresh
              If grade.Recordset.RecordCount > 0 Then
                 grade.Recordset.MoveFirst
                 While Not grade.Recordset.EOF
                 If Not IsNull(grade.Recordset!estoqueinicial) Then
                    If grade.Recordset!estoqueinicial > 0 Then
                       nCodigoMovEstoque = nCodZerarSaida
                       vcodmov = "6"
                       vnomemov = "Zerar Estoque - (Saida)"
                       vtipomov = "S"
                       nQtEst = grade.Recordset!estoqueinicial
                    ElseIf grade.Recordset!estoqueinicial < 0 Then
                       nCodigoMovEstoque = nCodZerarEntrada
                       vcodmov = "5"
                       vnomemov = "Zerar Estoque - (Entrada)"
                       vtipomov = "E"
                       nQtEst = grade.Recordset!estoqueinicial * -1
                    End If
                    If grade.Recordset!estoqueinicial <> 0 Then
                    With ItensMovEstoque.Recordset
                           .AddNew
                           !codigo = nCodigoMovEstoque
                           !codprod = grade.Recordset!codigo
                           !codmov = vcodmov
                           !nomemov = vnomemov
                           !tipomov = vtipomov
                           !Data = Date
                           !Loja = Form1.lojaAtual.Recordset!codigo
                           !quantidade = nQtEst
                           !preco = grade.Recordset!precocompra
                           !Total = grade.Recordset!precocompra * grade.Recordset!estoqueinicial
                           !codcor = grade.Recordset!COR
                           !codtam = grade.Recordset!tamanho
                           .Update
                      End With
                      grade.Recordset!estoqueinicial = 0
                      grade.Recordset.Update
                      End If
                 End If
                 grade.Recordset.MoveNext
                 barra.Value = nreg
                 nreg = nreg + 1
                 Wend
              End If
        MsgBox "Estoque zerado com sucesso !!!!!", vbInformation, "Zerar estoque"
Exit Sub
skjdskjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro
    
    nRet = VerificaAcesso(Me.Name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    
    CODGRUPO.Text = "0"
    grupoatual.Text = "TODOS"
    CODSUBGRUPO.Text = "0"
    DataCombo1 = "TODOS"
    CODFORN.Text = "0"
    DataCombo2 = "TODOS"
    Grupo.RecordSource = "SELECT * FROM GRUPO WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
    Grupo.Refresh
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
