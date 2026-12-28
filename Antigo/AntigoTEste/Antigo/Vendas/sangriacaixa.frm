VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form sangriacaixa 
   Caption         =   "Sangria"
   ClientHeight    =   5265
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6720
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   6720
   StartUpPosition =   2  'CenterScreen
   Begin MSMask.MaskEdBox MaskEdBox1 
      Height          =   330
      Left            =   990
      TabIndex        =   4
      Top             =   135
      Width           =   1605
      _ExtentX        =   2831
      _ExtentY        =   582
      _Version        =   393216
      Format          =   "DD/MM/YYYY"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Sair"
      Height          =   855
      Left            =   5025
      Picture         =   "sangriacaixa.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4320
      Width           =   1635
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Confirma Retirada"
      Height          =   855
      Left            =   270
      Picture         =   "sangriacaixa.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4320
      Width           =   1635
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "sangriacaixa.frx":0884
      Height          =   3630
      Left            =   255
      TabIndex        =   0
      Top             =   630
      Width           =   6420
      _ExtentX        =   11324
      _ExtentY        =   6403
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "** Valor Para Retirada do Caixa **"
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Tipo"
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
         DataField       =   "saldoconta"
         Caption         =   "Saldo Atual"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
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
            ColumnWidth     =   2894,74
         EndProperty
         BeginProperty Column01 
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1349,858
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   345
      Left            =   1635
      Top             =   1575
      Visible         =   0   'False
      Width           =   2910
      _ExtentX        =   5133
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc plano 
      Height          =   345
      Left            =   1635
      Top             =   1245
      Visible         =   0   'False
      Width           =   2910
      _ExtentX        =   5133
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
      RecordSource    =   "select * from planodecontas where codigo=null"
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   345
      Left            =   1470
      Top             =   1470
      Visible         =   0   'False
      Width           =   2910
      _ExtentX        =   5133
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
      RecordSource    =   "select * from SANGRIA where codigo=null"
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
      Caption         =   "Dia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   405
      TabIndex        =   3
      Top             =   150
      Width           =   885
   End
End
Attribute VB_Name = "sangriacaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo sksjdk
If MsgBox("Confirma a Retirada do Caixa do dia " & Format(MaskEdBox1, "d/m/yy") & " com os dados Informados ? ", vbYesNo) = vbYes Then
datPrimaryrs.Refresh
With abrir.Recordset
    If .RecordCount > 0 Then
        .MoveFirst
       While Not .EOF
                 If !VALOR > 0 Then
                    datPrimaryrs.Recordset.AddNew
                 'Else
                 '    datPrimaryrs.RecordSource = "select * from caixa where conta='" & !conta & "' and inicio='S' and data='" & Format(Date, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and tipo='Saída'"
                 '    datPrimaryrs.Refresh
                 'End If
                 
                 datPrimaryrs.Recordset!conta = !conta
                 datPrimaryrs.Recordset!Descricao = !Descricao & "(Sangria)"
                 datPrimaryrs.Recordset!TIPO = "Saída"
                 datPrimaryrs.Recordset!Data = Date
                 datPrimaryrs.Recordset!VALOR = !VALOR
                 datPrimaryrs.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                 datPrimaryrs.Recordset!VALOR = !VALOR
                 datPrimaryrs.Recordset!inicio = "R"
                 datPrimaryrs.Recordset.Update
                 abrir.Recordset!confirmado = "S"
                 abrir.Recordset.Update
                 End If
                 .MoveNext
                 
       Wend
       .MoveFirst
    End If
    MsgBox "Retirada feita COM SUCESSO.", vbInformation
    Unload Me
    
End With
End If
Exit Sub
sksjdk:
MsgBox Err.Description

End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                SendKeys "{down}"
            End If
End Sub

Private Sub Form_Activate()
On Error GoTo dskfjdsk
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

        MaskEdBox1 = Date
        
        abrir.RecordSource = "select * from sangria where data='" & Format(Date, "DD/MM/YY") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
        abrir.Refresh
        
            With abrir.Recordset
                 
                     While Not .EOF
                           .Delete
                           .MoveNext
                     Wend
                     
                 
            End With
        
        
        plano.Refresh
       
       
        'If abrir.Recordset.RecordCount = 0 Then
           With plano.Recordset
                plano.RecordSource = "select * from planodecontas where conta like '1%' and origem = 'A' and loja=" & Form1.lojaAtual.Recordset!codigo
                plano.Refresh
                If plano.Recordset.RecordCount > 0 Then
                   plano.Recordset.MoveFirst
                   
                   
                   While Not plano.Recordset.EOF
                             sangriacaixa.Refresh
                             abrir.Recordset.AddNew
                             abrir.Recordset!Data = Date
                             abrir.Recordset!conta = plano.Recordset!conta
                             abrir.Recordset!Descricao = plano.Recordset!Descricao
                             datPrimaryrs.RecordSource = "select sum(valor) as TotalEntrada from caixa where conta='" & plano.Recordset!conta & "' and tipo='Entrada' and data='" & Format(MaskEdBox1, "MM/DD/YY") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                             datPrimaryrs.Refresh
                             nTotalEntrada = IIf(IsNull(datPrimaryrs.Recordset!totalentrada), 0, datPrimaryrs.Recordset!totalentrada)
                         
                             
                             datPrimaryrs.RecordSource = "select sum(valor) as TotalSaida from caixa where conta='" & plano.Recordset!conta & "' and tipo='Saída' and data='" & Format(MaskEdBox1, "MM/DD/YY") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                             datPrimaryrs.Refresh
                             nTotalSaida = IIf(IsNull(datPrimaryrs.Recordset!totalsaida), 0, datPrimaryrs.Recordset!totalsaida)
                             abrir.Recordset!saldoconta = nTotalEntrada - nTotalSaida
                             abrir.Recordset!VALOR = 0
                             
                             abrir.Recordset!confirmado = "N"
                             abrir.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                             abrir.Recordset.Update
                             
                              plano.Recordset.MoveNext
                   Wend
                   datPrimaryrs.RecordSource = "select * from caixa where codigo=null"
                   datPrimaryrs.Refresh
                   abrir.Recordset.MoveFirst
                End If
           End With
       ' Else
           
        '
       ' End If
       Exit Sub
dskfjdsk:
       MsgBox Err.Description
       Resume Next
       
End Sub

