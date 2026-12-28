VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConsultaCores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Cores"
   ClientHeight    =   3360
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5265
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3360
   ScaleWidth      =   5265
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "&Incluir "
      Height          =   750
      Left            =   1935
      Picture         =   "ConsultaCores.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2565
      Width           =   1305
   End
   Begin VB.TextBox Text1 
      Height          =   330
      Left            =   2025
      TabIndex        =   3
      Top             =   30
      Width           =   3120
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ConsultaCores.frx":0532
      Height          =   1995
      Left            =   30
      TabIndex        =   2
      Top             =   450
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   3519
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowDelete     =   -1  'True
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   720
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3795,024
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   480
      Left            =   45
      Top             =   0
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   847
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
      RecordSource    =   "select * from cores ORDER BY DESCRICAO"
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   750
      Left            =   3885
      Picture         =   "ConsultaCores.frx":054D
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2550
      Width           =   1305
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Escolhe <Enter>"
      Height          =   750
      Left            =   195
      Picture         =   "ConsultaCores.frx":098F
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2550
      Width           =   1305
   End
   Begin MSAdodcLib.Adodc itensgrades 
      Height          =   330
      Left            =   3420
      Top             =   1095
      Visible         =   0   'False
      Width           =   1365
      _ExtentX        =   2408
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
      RecordSource    =   "select * from itensgradeproduto"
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
      Caption         =   "Procurar"
      Height          =   210
      Left            =   1350
      TabIndex        =   5
      Top             =   105
      Width           =   900
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   870
      Left            =   30
      Top             =   2490
      Width           =   5265
   End
End
Attribute VB_Name = "ConsultaCores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdAdd_Click()
 On Error GoTo AddErr
    With CadastroProdutos.tabeladegrades.Recordset
              If .RecordCount >= 0 And .RecordCount = 1 Then
              
                  .MoveFirst
                  
                  If IsNull(!precovenda) And IsNull(!COR) And IsNull(!tamanho) Then
                     .Delete
                  End If
                  
              End If
              If .RecordCount > 0 Then
                  .MoveFirst
                  .Find ("CODICORPROD='" & datPrimaryRs.Recordset!codigo & "'")
                  If Not .EOF Then
                     MsgBox "Cor já foi incluida na grade !!!", vbInformation, "Inclusão de Cor"
                     Exit Sub
                  End If
                  
                    
              End If
        End With
   With CadastroProdutos

        .dtgrade.RecordSource = "SELECT * FROM GRADE WHERE CODIGO=" & Val(.txtFields(12)) & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
        .dtgrade.Refresh
        If .dtgrade.Recordset.RecordCount = 0 Then 'Não possui grade
              .tabeladegrades.Recordset.AddNew
            
              .tabeladegrades.Recordset!codigo = .dtprod1.Recordset!CHAVEUNICA
              .tabeladegrades.Recordset!codicorprod = datPrimaryRs.Recordset!codigo
              .tabeladegrades.Recordset!COR = datPrimaryRs.Recordset!Descricao
              .tabeladegrades.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
               
               
              
              .tabeladegrades.Recordset!precocompra = CCur(CadastroProdutos.MaskEdBox4)
              .tabeladegrades.Recordset!precovenda = 0
              .tabeladegrades.Recordset!estoqueinicial = 0
              
              nCodSequencia = 1
              
              .tabeladegrades.Recordset.Update
              cCodbarraint = "789" & Repli("0", 9 - Len(Trim(.tabeladegrades.Recordset!CHAVEUNICA))) & Trim(Str(.tabeladegrades.Recordset!CHAVEUNICA))
              cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
              .tabeladegrades.Recordset!codbarraint = cCodbarraint
              .tabeladegrades.Recordset.Update
              
              MsgBox "Cor << " & datPrimaryRs.Recordset!Descricao & " >> lançada com sucesso!!!!"
              Exit Sub
        End If
        nChaveUNGrade = .dtgrade.Recordset!CHAVEUNICA
        itensgrades.RecordSource = "SELECT * FROM ITENSTABGRADE where CODIGO=" & nChaveUNGrade
        itensgrades.Refresh
        itensgrades.Recordset.MoveFirst
        
        nCodSequencia = 1
        While Not itensgrades.Recordset.EOF
              .tabeladegrades.Recordset.AddNew
            
              .tabeladegrades.Recordset!codigo = .dtprod1.Recordset!CHAVEUNICA
              .tabeladegrades.Recordset!codicorprod = datPrimaryRs.Recordset!codigo
              .tabeladegrades.Recordset!COR = datPrimaryRs.Recordset!Descricao
              .tabeladegrades.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
              .tabeladegrades.Recordset!tamanho = itensgrades.Recordset!tamanho
               
              
              .tabeladegrades.Recordset!precocompra = CCur(CadastroProdutos.MaskEdBox4)
              .tabeladegrades.Recordset!precovenda = 0
              .tabeladegrades.Recordset!estoqueinicial = 0
              
               
              
              .tabeladegrades.Recordset.Update
              cCodbarraint = "789" & Repli("0", 9 - Len(Trim(.tabeladegrades.Recordset!CHAVEUNICA))) & Trim(Str(.tabeladegrades.Recordset!CHAVEUNICA))
              cCodbarraint = cCodbarraint & Digito13(cCodbarraint)
              .tabeladegrades.Recordset!codbarraint = cCodbarraint
              .tabeladegrades.Recordset.Update
              
              itensgrades.Recordset.MoveNext
              nCodSequencia = nCodSequencia + 1
        Wend
        .tabeladegrades.Refresh
        MsgBox "Cor << " & datPrimaryRs.Recordset!Descricao & " >> lançada com sucesso!!!!"
         
   End With
  Exit Sub
AddErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdClose_Click()
Unload Me
 
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbEnter Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

 

Private Sub datPrimaryRs_Reposition()
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
End Sub

Private Sub Command1_Click()
On Error GoTo kdfjkdf

nNovaCor = InputBox("Digite o nome da Cor :", "Inclusão de Cor")
If datPrimaryRs.Recordset.RecordCount > 0 Then
datPrimaryRs.Recordset.MoveFirst
datPrimaryRs.Recordset.Find ("DESCRICAO='" & nNovaCor & "'")
If Not datPrimaryRs.Recordset.EOF Then
   MsgBox "A Cor " & nNovaCor & " ja existe com nº" & datPrimaryRs.Recordset!codigo, vbInformation, "Inclusão de Cores"
   Exit Sub
End If
End If
If MsgBox("Deseja incluir a cor << " & nNovaCor & " >>", vbYesNo, "Inclusão de Cores") = vbYes Then
   
   datPrimaryRs.RecordSource = "select max(codigo) as nCodigoMaior from cores where loja=" & Form1.lojaAtual.Recordset!codigo
   datPrimaryRs.Refresh
   If IsNull(datPrimaryRs.Recordset!nCodigoMaior) Then
      nCodigoCor = 1
   Else
      nCodigoCor = datPrimaryRs.Recordset!nCodigoMaior + 1
   End If
   
   datPrimaryRs.RecordSource = "select * from cores where loja=" & Form1.lojaAtual.Recordset!codigo & " order by descricao"
   datPrimaryRs.Refresh
   With datPrimaryRs.Recordset
        .AddNew
        !codigo = nCodigoCor
        !Loja = Form1.lojaAtual.Recordset!codigo
        !Descricao = nNovaCor
        .Update
   End With
   
End If



Exit Sub
kdfjkdf:
MsgBox Err.Description
Resume Next
End Sub


Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
              
               cmdAdd_Click
               
            ElseIf KeyAscii = vbKeyEscape Then
                    KeyAscii = 0
                   cmdClose_Click
            End If
End Sub

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 13 Then
            '   cmdAdd_Click
            ElseIf KeyCode = 27 Then
                   cmdClose_Click
            End If
End Sub

Private Sub Form_Activate()
            dbgrid1.SetFocus
            datPrimaryRs.RecordSource = "select * from cores where loja=" & Form1.lojaAtual.Recordset!codigo & " order by descricao"
            datPrimaryRs.Refresh
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo fkdkjkjk

If KeyCode >= 32 Then

   datPrimaryRs.Recordset.MoveFirst
   datPrimaryRs.Recordset.Find ("descricao LIKE '" & Text1 & "*'")
   If datPrimaryRs.Recordset.EOF Then
      MsgBox "Cor não cadastrada"
      datPrimaryRs.Recordset.MoveFirst
   End If
End If
If KeyCode = 13 Then
   cmdAdd.SetFocus
End If
Exit Sub
fkdkjkjk:
MsgBox Err.Description
Resume Next

End Sub
