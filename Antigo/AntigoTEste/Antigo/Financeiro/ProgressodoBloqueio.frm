VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form ProgressoBloq 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Form5"
   ClientHeight    =   1290
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6270
   Icon            =   "ProgressodoBloqueio.frx":0000
   LinkTopic       =   "Form5"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1290
   ScaleWidth      =   6270
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar barra 
      Height          =   465
      Left            =   255
      TabIndex        =   0
      Top             =   645
      Width           =   5820
      _ExtentX        =   10266
      _ExtentY        =   820
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSAdodcLib.Adodc RegistroBloq 
      Height          =   330
      Left            =   -120
      Top             =   720
      Visible         =   0   'False
      Width           =   1950
      _ExtentX        =   3440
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * FROM BloqueiosEfetuados"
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
   Begin MSAdodcLib.Adodc ocorrencias 
      Height          =   330
      Left            =   -90
      Top             =   720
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=PRINCIPAL;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "SELECT * FROM OcorrenciasDosClientes WHERE idunico=NULL"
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
      Enabled         =   0   'False
      Interval        =   500
      Left            =   120
      Top             =   720
   End
   Begin VB.TextBox tipo 
      Height          =   285
      Left            =   0
      TabIndex        =   2
      Top             =   840
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bloqueio de Clientes em Execução...Aguade Conclusão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   5775
   End
End
Attribute VB_Name = "ProgressoBloq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim nTempo As String
Dim nPinta As Integer
Private Sub Animation1_Click()

End Sub

Private Sub Form_Activate()

On Error GoTo sdjasdk
inicio:
Label1 = IIf(tipo = "Bloqueio", "Bloqueio de Clientes em Execução...Aguarde Conclusão", "Desbloqueio de Clientes em Execução...Aguarde Conclusão")

 If nPinta = 1 Then
    Me.Refresh
    nPinta = 2
End If
'If DateDiff("S", nTempo, Time) <= 2 Then
'   GoTo inicio
'End If
If tipo = "Bloqueio" Then
With ClientesBloqueio.Clientes.Recordset
      .MoveLast
      barra.Max = .RecordCount
      barra.Min = 1
      nRegLidos = 1
     .MoveFirst
     RegistroBloq.Refresh
     ocorrencias.Refresh
     While Not .EOF
                 
               If Len(Trim(IIf(IsNull(![Bloquear ?]), "", ![Bloquear ?]))) = 0 Then
                      !Bloqueio = 1
                      !motivo = "Bloqueado por DEBITO. Consultar Extrato do Cliente"
                      !ultimaocorrencia = Date
                      !codultimaocorrencia = 1
                   
                  .Update
                  nCodCliente = !idunico
                  With ocorrencias.Recordset
                        .AddNew
                        !idcliente = nCodCliente
                        !codocorrencia = 1
                        !Data = Date
                        .Update
                  End With
               End If
       
               barra.Value = nRegLidos
               nRegLidos = nRegLidos + 1
               
               .MoveNext
               
     Wend
     With RegistroBloq.Recordset
          If .RecordCount = 0 Then
             .AddNew
          Else
             .MoveFirst
          End If
          !Data = Date
          .Update
     End With
     MsgBox "Bloqueio dos Clientes CONCLUIDO", vbInformation, "Conclusão do Bloqueio"
     Unload Me
     
End With


Else ' Desbloqueio
     With Desbloquear
          ocorrencias.Refresh
          If .Option1 = True Then
             .Clientes.RecordSource = "Select bloqueio,motivo,ultimaocorrencia,codultimaocorrencia,idunico,nome,codigo from clientes where bloqueio=1"
             .Clientes.Refresh
          End If
          If .Clientes.Recordset.RecordCount = 0 Then
              MsgBox "Os clientes bloqueado não foram localizados", vbInformation, "Clientes não Localizados"
              Unload Me
              Exit Sub
          End If
                .Clientes.Recordset.MoveLast
                barra.Max = .Clientes.Recordset.RecordCount
                barra.Min = 1
                .Clientes.Recordset.MoveFirst
                nRegLidos = 1
               While Not .Clientes.Recordset.EOF
                         .Clientes.Recordset!Bloqueio = 0
                         .Clientes.Recordset!motivo = ""
                         .Clientes.Recordset!ultimaocorrencia = Date
                         .Clientes.Recordset!codultimaocorrencia = 5
                         .Clientes.Recordset.Update
                         nCodCliente = .Clientes.Recordset!idunico
                         With ocorrencias.Recordset
                              .AddNew
                              !idcliente = nCodCliente
                              !codocorrencia = 5
                              !Data = Date
                              .Update
                         End With
                         barra.Value = nRegLidos
                         nRegLidos = nRegLidos + 1

               
                         .Clientes.Recordset.MoveNext
                Wend
                MsgBox "Desbloqueio dos Clientes CONCLUIDO", vbInformation, "Conclusão do Desbloqueio"
                Unload Me
          
     End With
End If
Exit Sub
sdjasdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
 
nTempo = Time
nPinta = 1
End Sub

 
