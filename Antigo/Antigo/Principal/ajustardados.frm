VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form ajustarDadosRel 
   Caption         =   "Ajustar Dados para os Relatorios"
   ClientHeight    =   1755
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3825
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   3825
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "&Iniciar Ajuste"
      Height          =   570
      Left            =   720
      TabIndex        =   0
      Top             =   1080
      Width           =   2505
   End
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   330
      Left            =   960
      Top             =   120
      Width           =   2190
      _ExtentX        =   3863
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
      RecordSource    =   "select * from dadosorc where recebido='S'"
      Caption         =   "dadosorc"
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
   Begin MSAdodcLib.Adodc itensorc 
      Height          =   330
      Left            =   960
      Top             =   720
      Width           =   2190
      _ExtentX        =   3863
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
      RecordSource    =   "select * from itensorc where codigo=null"
      Caption         =   "itensorc"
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
   Begin MSAdodcLib.Adodc itensdevolvidos 
      Height          =   330
      Left            =   975
      Top             =   420
      Width           =   2190
      _ExtentX        =   3863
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
      RecordSource    =   "select * from itensdevolvidos where codigo=null"
      Caption         =   "itensdevolvidos"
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
Attribute VB_Name = "ajustarDadosRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo sdkfdjk

dadosorc.Refresh
With dadosorc.Recordset
    .MoveFirst
     While Not .EOF
InicioLaco:
                DoEvents
                Me.Caption = "Processao Registro " & .AbsolutePosition & " de " & .RecordCount
               nValorDesconto = IIf(IsNull(!Desconto), 0, !Desconto)
               itensorc.RecordSource = "select sum(total) as TotalBruto from itensorc where codigo=" & !codigo
               itensorc.Refresh
               nBrutoVenda = 0
               If Not IsNull(itensorc.Recordset!totalbruto) Then
                  nBrutoVenda = itensorc.Recordset!totalbruto
                  If nBrutoVenda = 0 Then
                     .MoveNext
                     GoTo InicioLaco
                  End If
               
                   
               
               
               itensdevolvidos.RecordSource = "select sum(total) as TotalBrutoDevolvido from itensdevolvidos where codigo=" & !codigo
               itensdevolvidos.Refresh
               nBrutoDevolvido = 0
               
               If Not IsNull(itensdevolvidos.Recordset!TotalBrutoDevolvido) Then
                  nBrutoDevolvido = itensdevolvidos.Recordset!TotalBrutoDevolvido
               Else
                  nBrutoDevolvido = 0
               End If
               
               
               If nBrutoVenda > 0 Then
                  nValorTotalAbatimento = nValorDesconto + nBrutoDevolvido
               End If
               nPercDesconto = (100 * nValorTotalAbatimento) / nBrutoVenda
               
               
               itensorc.RecordSource = "select * from itensorc where codigo=" & !codigo
               itensorc.Refresh
               With itensorc.Recordset
                    .MoveFirst
                    While Not .EOF
                               nValorAbatimentoItem = (!total * nPercDesconto) / 100
                               If nValorAbatimentoItem <> 0 Then
                                  !liquido = !total - nValorAbatimentoItem
                               Else
                                  !liquido = !total
                               End If
                               .Update
                              .MoveNext
                    Wend
               End With
               
               End If
               .MoveNext
     Wend
     MsgBox "Dados Ajustados para o relatorio"
End With



Exit Sub
sdkfdjk:
MsgBox Err.Description
Resume Next
End Sub
