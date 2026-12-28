VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form sangriacaixa 
   Caption         =   "Sangria"
   ClientHeight    =   9900
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12045
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9900
   ScaleWidth      =   12045
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1_ 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   765
      Left            =   255
      TabIndex        =   5
      Top             =   8655
      Visible         =   0   'False
      Width           =   6345
   End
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
   Begin MSDataGridLib.DataGrid dbgLotes_ 
      Bindings        =   "sangriacaixa.frx":0898
      Height          =   2145
      Left            =   6585
      TabIndex        =   6
      Top             =   7290
      Visible         =   0   'False
      Width           =   5220
      _ExtentX        =   9208
      _ExtentY        =   3784
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   17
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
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
   Begin MSDataGridLib.DataGrid gradedeprodutos_ 
      Bindings        =   "sangriacaixa.frx":08B5
      Height          =   1905
      Left            =   6585
      TabIndex        =   7
      Top             =   5415
      Visible         =   0   'False
      Width           =   5220
      _ExtentX        =   9208
      _ExtentY        =   3360
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   17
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   5
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "Tamanho"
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
         DataField       =   "Referencia"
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
      BeginProperty Column03 
         DataField       =   "Venda"
         Caption         =   "Preço"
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
         DataField       =   "estoque"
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
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1454,74
         EndProperty
         BeginProperty Column03 
            DividerStyle    =   1
            ColumnWidth     =   780,095
         EndProperty
         BeginProperty Column04 
            DividerStyle    =   1
            ColumnWidth     =   884,976
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DBGRID5_ 
      Bindings        =   "sangriacaixa.frx":08D2
      Height          =   3240
      Left            =   255
      TabIndex        =   8
      Top             =   5415
      Visible         =   0   'False
      Width           =   6345
      _ExtentX        =   11192
      _ExtentY        =   5715
      _Version        =   393216
      AllowUpdate     =   0   'False
      Appearance      =   0
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   17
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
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
         DataField       =   "unidade"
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
      BeginProperty Column03 
         DataField       =   "Localizacao"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3435,024
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1094,74
         EndProperty
      EndProperty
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
datPrimaryRS.Refresh
With abrir.Recordset
    If .RecordCount > 0 Then
        .MoveFirst
       While Not .EOF
                 If !valor > 0 Then
                    datPrimaryRS.Recordset.AddNew
                 'Else
                 '    datPrimaryrs.RecordSource = "select * from caixa where conta='" & !conta & "' and inicio='S' and data='" & Format(Date, "mm/dd/yy") & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and tipo='Saída'"
                 '    datPrimaryrs.Refresh
                 'End If
                 
                 datPrimaryRS.Recordset!conta = !conta
                 datPrimaryRS.Recordset!descricao = !descricao & "(Sangria)"
                 datPrimaryRS.Recordset!TIPO = "Saída"
                 datPrimaryRS.Recordset!Data = date
                 datPrimaryRS.Recordset!valor = !valor
                 datPrimaryRS.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                 datPrimaryRS.Recordset!valor = !valor
                 datPrimaryRS.Recordset!inicio = "R"
                 datPrimaryRS.Recordset.Update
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

        MaskEdBox1 = date
        
        abrir.RecordSource = "select * from sangria where data='" & Format(date, "DD/MM/YY") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
        abrir.Refresh
        
            With abrir.Recordset
                 
                     While Not .EOF
                           .Delete
                           .MoveNext
                     Wend
                     
                 
            End With
        
        
        Plano.Refresh
       
       
        'If abrir.Recordset.RecordCount = 0 Then
           With Plano.Recordset
                Plano.RecordSource = "select * from planodecontas where conta like '1%' and origem = 'A' and loja=" & Form1.lojaAtual.Recordset!codigo
                Plano.Refresh
                If Plano.Recordset.RecordCount > 0 Then
                   Plano.Recordset.MoveFirst
                   
                   
                   While Not Plano.Recordset.EOF
                             sangriacaixa.Refresh
                             abrir.Recordset.AddNew
                             abrir.Recordset!Data = date
                             abrir.Recordset!conta = Plano.Recordset!conta
                             abrir.Recordset!descricao = Plano.Recordset!descricao
                             datPrimaryRS.RecordSource = "select sum(valor) as TotalEntrada from caixa where conta='" & Plano.Recordset!conta & "' and tipo='Entrada' and data='" & Format(MaskEdBox1, "MM/DD/YY") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                             datPrimaryRS.Refresh
                             nTotalEntrada = IIf(IsNull(datPrimaryRS.Recordset!totalentrada), 0, datPrimaryRS.Recordset!totalentrada)
                         
                             
                             datPrimaryRS.RecordSource = "select sum(valor) as TotalSaida from caixa where conta='" & Plano.Recordset!conta & "' and tipo='Saída' and data='" & Format(MaskEdBox1, "MM/DD/YY") & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                             datPrimaryRS.Refresh
                             nTotalSaida = IIf(IsNull(datPrimaryRS.Recordset!totalsaida), 0, datPrimaryRS.Recordset!totalsaida)
                             abrir.Recordset!saldoconta = nTotalEntrada - nTotalSaida
                             abrir.Recordset!valor = 0
                             
                             abrir.Recordset!confirmado = "N"
                             abrir.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                             abrir.Recordset.Update
                             
                              Plano.Recordset.MoveNext
                   Wend
                   datPrimaryRS.RecordSource = "select * from caixa where codigo=null"
                   datPrimaryRS.Refresh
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

Private Sub Form_Load()

nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

End Sub
