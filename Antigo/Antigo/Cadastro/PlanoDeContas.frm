VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form PlanoDeContas 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Plano de Contas do Caixa"
   ClientHeight    =   5640
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11850
   Icon            =   "PlanoDeContas.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5640
   ScaleWidth      =   11850
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraPlano 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      Height          =   1095
      Left            =   3960
      TabIndex        =   21
      Top             =   1800
      Visible         =   0   'False
      Width           =   4815
      Begin DevPowerFlatBttn.FlatBttn FlatBttn1 
         Height          =   360
         Left            =   4200
         TabIndex        =   25
         Top             =   600
         Width           =   480
         _ExtentX        =   847
         _ExtentY        =   635
         BackColor       =   4210752
         Caption         =   "OK"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TextColor       =   16777215
         Object.ToolTipText     =   ""
         MousePointer    =   1
      End
      Begin VB.CheckBox Check2 
         BackColor       =   &H00404040&
         Caption         =   "Sintético (Raiz)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2160
         TabIndex        =   24
         Top             =   720
         Width           =   1935
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00404040&
         Caption         =   "Analítico (Filho)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   120
         TabIndex        =   23
         Top             =   720
         Width           =   2055
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "  Plano de Contas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   120
         TabIndex        =   22
         Top             =   120
         Width           =   4575
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Imprimir Plano"
      Height          =   765
      Left            =   3840
      Picture         =   "PlanoDeContas.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   5040
      Picture         =   "PlanoDeContas.frx":298E
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Apagar"
      Height          =   765
      Left            =   2640
      Picture         =   "PlanoDeContas.frx":3590
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar"
      Height          =   765
      Left            =   1440
      Picture         =   "PlanoDeContas.frx":4206
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   4680
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Novo"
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
      Left            =   240
      Picture         =   "PlanoDeContas.frx":4C7A
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   4680
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Height          =   4335
      Left            =   80
      TabIndex        =   3
      Top             =   200
      Width           =   6255
      Begin VB.TextBox Text1 
         DataField       =   "origem"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   3
         Left            =   1605
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   3360
         Width           =   840
      End
      Begin VB.ComboBox Combo1 
         DataField       =   "tipo"
         DataSource      =   "Plano"
         Height          =   315
         ItemData        =   "PlanoDeContas.frx":5839
         Left            =   1065
         List            =   "PlanoDeContas.frx":5843
         TabIndex        =   10
         Top             =   2400
         Width           =   2505
      End
      Begin VB.TextBox Text1 
         DataField       =   "descricao"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   2
         Left            =   1065
         TabIndex        =   8
         Top             =   1680
         Width           =   5025
      End
      Begin VB.TextBox Text1 
         DataField       =   "conta"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   1
         Left            =   1065
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   960
         Width           =   2205
      End
      Begin VB.TextBox Text1 
         DataField       =   "codigo"
         DataSource      =   "Plano"
         Height          =   300
         Index           =   0
         Left            =   1065
         TabIndex        =   4
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "( S ) - Sintética"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   14
         Top             =   3240
         Width           =   1230
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "( A ) - Analítica"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   13
         Top             =   3600
         Width           =   1215
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   11
         Top             =   2430
         Width           =   360
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   9
         Top             =   1740
         Width           =   870
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conta"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   7
         Top             =   975
         Width           =   495
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   5
         Top             =   270
         Width           =   585
      End
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   5295
      Left            =   6390
      TabIndex        =   0
      Top             =   270
      Width           =   5295
      _ExtentX        =   9340
      _ExtentY        =   9340
      _Version        =   393217
      Style           =   7
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   9315
      Top             =   750
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "PlanoDeContas.frx":5857
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Plano 
      Height          =   330
      Left            =   9840
      Top             =   2760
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
      RecordSource    =   "select * from PlanoDeContas where codigo=null"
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
   Begin VB.CommandButton command1 
      Caption         =   "Command1"
      Height          =   405
      Left            =   8520
      TabIndex        =   2
      Top             =   3000
      Visible         =   0   'False
      Width           =   1020
   End
   Begin Crystal.CrystalReport relplano 
      Left            =   8880
      Top             =   2640
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "plano.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.Label Label8 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   75
      TabIndex        =   15
      Top             =   4590
      Width           =   6255
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00DCF9FA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Estrutura do Plano de Contas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   6390
      TabIndex        =   1
      Top             =   0
      Width           =   5265
   End
End
Attribute VB_Name = "PlanoDeContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vErroAjuste As Boolean

Public Sub Carrega_Plano_De_Contas()
On Error GoTo AddErr
    
    Dim imgX As ListImage
    Dim nodX As Node

    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & " AND (nivel1 > 0) AND (nivel2 <= 0 OR nivel2 is null) AND (nivel3 <= 0 OR nivel3 is null) AND (nivel4 <= 0 OR nivel4 is null) ORDER BY nivel1"
    Plano.Refresh
    With Plano.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                Set nodX = TreeView1.Nodes.Add(, , , Trim(!conta) & " - " & !Descricao, 1)
                .MoveNext
           Wend
        End If
    End With
    
    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & " AND (nivel1 > 0) AND (nivel2 > 0) AND (nivel3 <= 0 OR nivel3 is null) AND (nivel4 <= 0 OR nivel4 is null) ORDER BY nivel2"
    Plano.Refresh
    With Plano.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                For i = 1 To TreeView1.Nodes.Count
                    cItem = TreeView1.Nodes.Item(i)
                    npos = InStr(cItem, "-")
                    cPai = Trim(Mid(cItem, 1, npos - 1))
                    cBusca = NivelSuperior(Trim(!conta))
                    If cPai = cBusca Then
                        Set nodX = TreeView1.Nodes.Add(i, tvwChild, , Trim(!conta) & " - " & !Descricao, 1)
                        .MoveNext
                        If .EOF = True Then
                            i = TreeView1.Nodes.Count
                        Else
                            i = 0
                        End If
                    End If
                Next
           Wend
        End If
    End With
    
    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & " AND (nivel1 > 0) AND (nivel2 > 0) AND (nivel3 > 0) AND (nivel4 <= 0 OR nivel4 is null) ORDER BY nivel3"
    Plano.Refresh
    With Plano.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                For i = 1 To TreeView1.Nodes.Count
                    cItem = TreeView1.Nodes.Item(i)
                    npos = InStr(cItem, "-")
                    cPai = Trim(Mid(cItem, 1, npos - 1))
                    cBusca = NivelSuperior(Trim(!conta))
                    If cPai = cBusca Then
                        Set nodX = TreeView1.Nodes.Add(i, tvwChild, , Trim(!conta) & " - " & !Descricao, 1)
                        .MoveNext
                        If .EOF = True Then
                            i = TreeView1.Nodes.Count
                        Else
                            i = 0
                        End If
                    End If
                Next
           Wend
        End If
    End With
    
    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & " AND (nivel1 > 0) AND (nivel2 > 0) AND (nivel3 > 0) AND (nivel4 > 0) ORDER BY nivel4"
    Plano.Refresh
    With Plano.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                For i = 1 To TreeView1.Nodes.Count
                    cItem = TreeView1.Nodes.Item(i)
                    npos = InStr(cItem, "-")
                    cPai = Trim(Mid(cItem, 1, npos - 1))
                    cBusca = NivelSuperior(Trim(!conta))
                    If cPai = cBusca Then
                        Set nodX = TreeView1.Nodes.Add(i, tvwChild, , Trim(!conta) & " - " & !Descricao, 1)
                        .MoveNext
                        If .EOF = True Then
                            i = TreeView1.Nodes.Count
                        Else
                            i = 0
                        End If
                    End If
                Next
           Wend
        End If
    End With
   


    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & "  order by conta"
    Plano.Refresh

Exit Sub
AddErr:
 MsgBox Err.Description
Resume Next
End Sub

Public Sub Carrega_Plano_Antigo()
On Error GoTo AddErr
    
    Dim imgX As ListImage
    Dim nodX As Node

    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & "  order by conta"
    Plano.Refresh
    With Plano.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                  If Len(Trim(!conta)) = 1 Then
                     Set nodX = TreeView1.Nodes.Add(, , , Trim(!conta) & " - " & !Descricao, 1)
                  Else
                      For i = 1 To TreeView1.Nodes.Count
                          cItem = TreeView1.Nodes.Item(i)
                          npos = InStr(cItem, "-")
                          cPai = Trim(Mid(cItem, 1, npos - 1))
                          cBusca = NivelSuperior(Trim(!conta))
                          If cPai = cBusca Then
                             Set nodX = TreeView1.Nodes.Add(i, tvwChild, , Trim(!conta) & " - " & !Descricao, 1)
                          End If
    
                      Next
                  End If
                .MoveNext
            Wend
         Else
            Exit Sub
         End If
    End With
    
    nodX.EnsureVisible ' Expand tree to show all nodes.
    Plano.RecordSource = "select * from PlanoDeContas where loja=" & Form1.lojaAtual.Recordset!codigo & "  order by conta"
    Plano.Refresh
    
    cmdAdd.Enabled = False
    cmdUpdate.Enabled = False
    cmdDelete.Enabled = False
    Command2.Enabled = False
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Ajusta_PlandoDeContas()
On Error GoTo AddErr
Dim i1 As Integer
Dim i2 As Integer
Dim i3 As Integer
Dim i4 As Integer
Dim vFim1 As Boolean
Dim vFim2 As Boolean
Dim vFim3 As Boolean
Dim vFim4 As Boolean
    
    vErroAjuste = False
    vFim1 = False
    vFim2 = False
    vFim3 = False
    vFim4 = False
    i1 = 0
    i2 = 0
    i3 = 0
    i4 = 0
    While Not vFim1 = True
        i1 = i1 + 1
        i2 = 0
        i3 = 0
        i4 = 0
        vFim2 = False
        vFim3 = False
        vFim4 = False
        Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta ='" & CStr(i1) & "'"
        Plano.Refresh
        If Plano.Recordset.RecordCount > 0 Then
            Plano.Recordset.MoveFirst
            While Not Plano.Recordset.EOF
                Plano.Recordset!nivel1 = i1
                Plano.Recordset.Update
                Plano.Recordset.MoveNext
            Wend
            While Not vFim2 = True
                i2 = i2 + 1
                i3 = 0
                i4 = 0
                vFim3 = False
                vFim4 = False
                Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta ='" & CStr(i1) & "." & CStr(i2) & "'"
                Plano.Refresh
                If Plano.Recordset.RecordCount > 0 Then
                    Plano.Recordset.MoveFirst
                    While Not Plano.Recordset.EOF
                        Plano.Recordset!nivel1 = i1
                        Plano.Recordset!nivel2 = i2
                        Plano.Recordset.Update
                        Plano.Recordset.MoveNext
                    Wend
                    While Not vFim3 = True
                        i3 = i3 + 1
                        i4 = 0
                        vFim4 = False
                        Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta ='" & CStr(i1) & "." & CStr(i2) & "." & CStr(i3) & "'"
                        Plano.Refresh
                        If Plano.Recordset.RecordCount > 0 Then
                            Plano.Recordset.MoveFirst
                            While Not Plano.Recordset.EOF
                                Plano.Recordset!nivel1 = i1
                                Plano.Recordset!nivel2 = i2
                                Plano.Recordset!nivel3 = i3
                                Plano.Recordset.Update
                                Plano.Recordset.MoveNext
                            Wend
                            While Not vFim4 = True
                                i4 = i4 + 1
                                Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta ='" & CStr(i1) & "." & CStr(i2) & "." & CStr(i3) & "." & CStr(i4) & "'"
                                Plano.Refresh
                                If Plano.Recordset.RecordCount > 0 Then
                                    Plano.Recordset.MoveFirst
                                    While Not Plano.Recordset.EOF
                                        Plano.Recordset!nivel1 = i1
                                        Plano.Recordset!nivel2 = i2
                                        Plano.Recordset!nivel3 = i3
                                        Plano.Recordset!nivel4 = i4
                                        Plano.Recordset.Update
                                        Plano.Recordset.MoveNext
                                    Wend
                                    Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta ='" & CStr(i1) & "." & CStr(i2) & "." & CStr(i3) & "." & CStr(i4) & ".1'"
                                    Plano.Refresh
                                    If Plano.Recordset.RecordCount > 0 Then
                                        MsgBox "O plano de contas da loja atual possui mais de cinco níveis. Você deve ajustar o plano decontas para até quatro níveis.", vbCritical, "DinnamuS - Plano de Contas"
                                        Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo
                                        Plano.Refresh
                                        While Not Plano.Recordset.EOF
                                            Plano.Recordset!nivel1 = 0
                                            Plano.Recordset.Update
                                            Plano.Recordset.MoveNext
                                        Wend
                                        vErroAjuste = True
                                        Exit Sub
                                    End If
                                Else
                                    Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta LIKE '" & CStr(i1) & "." & CStr(i2) & "." & CStr(i3) & ".%' AND (nivel4 <= 0 OR  nivel4 IS NULL)"
                                    Plano.Refresh
                                    If Plano.Recordset.RecordCount <= 0 Then
                                        vFim4 = True
                                    End If
                                End If
                            Wend
                        Else
                            Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta LIKE '" & CStr(i1) & "." & CStr(i2) & ".%' AND (nivel3 <= 0 OR  nivel3 IS NULL)"
                            Plano.Refresh
                            If Plano.Recordset.RecordCount <= 0 Then
                                vFim3 = True
                            End If
                        End If
                    Wend
                Else
                    Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND conta LIKE '" & CStr(i1) & ".%' AND (nivel2 <= 0 OR  nivel2 IS NULL)"
                    Plano.Refresh
                    If Plano.Recordset.RecordCount <= 0 Then
                        vFim2 = True
                    End If
                End If
            Wend
        Else
            Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND (nivel1 <= 0 OR  nivel1 IS NULL)"
            Plano.Refresh
            If Plano.Recordset.RecordCount <= 0 Then
                vFim1 = True
            End If
        End If
    Wend

Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Check1_GotFocus()
    Check2.Value = 0
End Sub

Private Sub Check2_GotFocus()
    Check1.Value = 0
End Sub


Private Sub FlatBttn1_Click()
On Error GoTo AddErr
Dim vNivel1 As Integer
Dim vNivel2 As Integer
Dim vNivel3 As Integer
Dim vNivel4 As Integer

    vNivel1 = 0
    vNivel2 = 0
    vNivel3 = 0
    vNivel4 = 0

    fraPlano.Visible = False
    TreeView1.Enabled = True
    cmdClose.Enabled = True
    Command2.Enabled = True
    cmdDelete.Enabled = True
    cmdUpdate.Enabled = True
    cmdAdd.Enabled = True
    Frame1.Enabled = True
    If Check1.Value = 1 Then
        If MsgBox("Você deseja criar uma extenção do plano?" & TreeView1.SelectedItem.Text, vbYesNo, "DinnamuS - Plano de Contas") = vbYes Then
            cItem = TreeView1.SelectedItem.Text
            npos = InStr(cItem, "-")
            cPai = Trim(Mid(cItem, 1, npos - 1))
            Plano.RecordSource = "SELECT * FROM PLANODECONTAS WHERE CONTA LIKE '" & cPai & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
            Plano.Refresh
            If Plano.Recordset.RecordCount = 1 Then
                If Plano.Recordset!origem = "S" Then
                    If Plano.Recordset!nivel2 > 0 Then
                        If Plano.Recordset!nivel3 > 0 Then
                            If Plano.Recordset!nivel4 > 0 Then
                                MsgBox "O Plano de Contas pode alcanças até no máximo 4 níveis.", vbInformation, "DinnamuS - Plano de Contas"
                                Exit Sub
                            Else
                                vNivel1 = Plano.Recordset!nivel1
                                vNivel2 = Plano.Recordset!nivel2
                                vNivel3 = Plano.Recordset!nivel2
                                Plano.RecordSource = "SELECT nivel1, nivel2, nivel3, nivel4 FROM PLANODECONTAS WHERE nivel1=" & Plano.Recordset!nivel1 & " and nivel2=" & Plano.Recordset!nivel2 & " and nivel3=" & Plano.Recordset!nivel3 & " and nivel4=" & Plano.Recordset!nivel4 & "  AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY nivel1, nivel2, nivel3, nivel4"
                                Plano.Refresh
                                If Plano.Recordset.RecordCount > 0 Then
                                    Plano.Recordset.MoveLast
                                    vNivel4 = Plano.Recordset!nivel4 + 1
                                Else
                                    vNivel4 = 1
                                End If
                            End If
                        Else
                            vNivel1 = Plano.Recordset!nivel1
                            vNivel2 = Plano.Recordset!nivel2
                            Plano.RecordSource = "SELECT nivel1, nivel2, nivel3 FROM PLANODECONTAS WHERE nivel1=" & Plano.Recordset!nivel1 & " and nivel2=" & Plano.Recordset!nivel2 & " and nivel3>0 and nivel4<=0 AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY nivel1, nivel2, nivel3"
                            Plano.Refresh
                            If Plano.Recordset.RecordCount > 0 Then
                                Plano.Recordset.MoveLast
                                vNivel3 = Plano.Recordset!nivel3 + 1
                            Else
                                vNivel3 = 1
                            End If
                        End If
                    Else
                        vNivel1 = Plano.Recordset!nivel1
                        Plano.RecordSource = "SELECT nivel1,nivel2 FROM PLANODECONTAS WHERE nivel1=" & Plano.Recordset!nivel1 & " and nivel2>0 and nivel3<=0 and nivel4<=0 AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY nivel1,nivel2"
                        Plano.Refresh
                        If Plano.Recordset.RecordCount > 0 Then
                            Plano.Recordset.MoveLast
                            vNivel2 = Plano.Recordset!nivel2 + 1
                        Else
                            vNivel2 = 1
                        End If
                    End If
                Else
                    MsgBox "Só se pode criar um plano de contas Analítico(Filho) se o plano raiz for Sintérico.", vbInformation, "DinnamuS - Plano de Contas"
                    Exit Sub
                End If
            Else
                MsgBox "Plano de contas inexistente ou duplicado.", vbInformation, "DinnamuS - Plano de Contas"
                Exit Sub
            End If
            Plano.RecordSource = "SELECT * FROM PLANODECONTAS WHERE loja=" & Form1.lojaAtual.Recordset!codigo
            Plano.Refresh
            Plano.Recordset.AddNew
            Plano.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
            Plano.Recordset!nivel1 = vNivel1
            Plano.Recordset!nivel2 = vNivel2
            Plano.Recordset!nivel3 = vNivel3
            Plano.Recordset!nivel4 = vNivel4
            Plano.Recordset!origem = "A"
            Plano.Recordset!conta = IIf(vNivel1 > 0, vNivel1, "") & IIf(vNivel2 > 0, "." & vNivel2, "") & IIf(vNivel3 > 0, "." & vNivel3, "") & IIf(vNivel4 > 0, "." & vNivel4, "")
            Plano.Recordset.Update

            nCodProdXX = Plano.Recordset!codigo
            Plano.RecordSource = "select * from PlanoDeContas where codigo=" & nCodProdXX & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
            Plano.Refresh
            
            Text1(2).SetFocus
        End If
    
    ElseIf Check2.Value = 1 Then
        If MsgBox("Você deseja criar uma nova raiz neste nível?", vbYesNo, "DinnamuS - Plano de Contas") = vbYes Then
            cItem = TreeView1.SelectedItem.Text
            npos = InStr(cItem, "-")
            cPai = Trim(Mid(cItem, 1, npos - 1))
            
            Plano.RecordSource = "SELECT * FROM PLANODECONTAS WHERE CONTA='" & cPai & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
            Plano.Refresh
            If Plano.Recordset.RecordCount = 1 Then
                If Plano.Recordset!nivel2 > 0 Then
                    If Plano.Recordset!nivel3 > 0 Then
                        If Plano.Recordset!nivel4 > 0 Then
                            MsgBox "Só se pode criar Plano de Contas Sintético até o nível 3, no nevel 4 é permitido apenas planos de Contas Analíticos(Filho).", vbInformation, "DinnamuS - Plano de Contas"
                            Exit Sub
                    Else
                            Plano.RecordSource = "SELECT nivel1, nivel2, nivel3 FROM PLANODECONTAS WHERE nivel1=" & Plano.Recordset!nivel1 & " and nivel2=" & Plano.Recordset!nivel2 & " and nivel3=" & Plano.Recordset!nivel3 & " and nivel4<=0 AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY nivel1, nivel2, nivel3"
                            Plano.Refresh
                            Plano.Recordset.MoveLast
                            vNivel1 = Plano.Recordset!nivel1
                            vNivel2 = Plano.Recordset!nivel2
                            vNivel3 = Plano.Recordset!nivel3 + 1
                        End If
                    Else
                        Plano.RecordSource = "SELECT nivel1, nivel2 FROM PLANODECONTAS WHERE nivel1=" & Plano.Recordset!nivel1 & " and nivel2=" & Plano.Recordset!nivel2 & " and nivel3<=0 and nivel4<=0 AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY nivel1, nivel2"
                        Plano.Refresh
                        Plano.Recordset.MoveLast
                        vNivel1 = Plano.Recordset!nivel1
                        vNivel2 = Plano.Recordset!nivel2 + 1
                    End If
                Else
                    Plano.RecordSource = "SELECT nivel1 FROM PLANODECONTAS WHERE nivel1=" & Plano.Recordset!nivel1 & " and nivel2<=0 and nivel3<=0 and nivel4<=0 AND LOJA=" & Form1.lojaAtual.Recordset!codigo & " GROUP BY nivel1"
                    Plano.Refresh
                    Plano.Recordset.MoveLast
                    vNivel1 = Plano.Recordset!nivel1 + 1
                End If
            Else
                MsgBox "Plano de contas inexistente ou duplicado.", vbInformation, "DinnamuS - Plano de Contas"
                Exit Sub
            End If
            Plano.RecordSource = "SELECT * FROM PLANODECONTAS WHERE loja=" & Form1.lojaAtual.Recordset!codigo
            Plano.Refresh
            Plano.Recordset.AddNew
            Plano.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
            Plano.Recordset!nivel1 = vNivel1
            Plano.Recordset!nivel2 = vNivel2
            Plano.Recordset!nivel3 = vNivel3
            Plano.Recordset!nivel4 = vNivel4
            Plano.Recordset!origem = "S"
            Plano.Recordset!conta = IIf(vNivel1 > 0, vNivel1, "") & IIf(vNivel2 > 0, "." & vNivel2, "") & IIf(vNivel3 > 0, "." & vNivel3, "") & IIf(vNivel4 > 0, "." & vNivel4, "")
            Plano.Recordset.Update

            nCodProdXX = Plano.Recordset!codigo
            Plano.RecordSource = "select * from PlanoDeContas where codigo=" & nCodProdXX & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
            Plano.Refresh
            
            Text1(2).SetFocus
        End If
    End If
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_Click()
On Error GoTo AddErr
    If Len(Trim(TreeView1.SelectedItem.Text)) > 0 Then
        fraPlano.Visible = True
        TreeView1.Enabled = False
        cmdClose.Enabled = False
        Command2.Enabled = False
        cmdDelete.Enabled = False
        cmdUpdate.Enabled = False
        cmdAdd.Enabled = False
        Frame1.Enabled = False
    End If
Exit Sub
AddErr:
MsgBox "Selecione um plano de contas primeiro.", vbInformation, "DinnamuS"
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdDelete_Click()
On Error GoTo sksdjksdk

If Plano.Recordset.AbsolutePosition > 0 Then
    If Plano.Recordset!nivel2 > 0 Then
        If Plano.Recordset!nivel3 > 0 Then
            If Plano.Recordset!nivel4 > 0 Then
                Plano.RecordSource = "SELECT * FROM planodecontas WHERE nivel1=" & Plano.Recordset!nivel1 & " AND nivel2=" & Plano.Recordset!nivel2 & " AND nivel3=" & Plano.Recordset!nivel3 & " AND nivel4=" & Plano.Recordset!nivel4
                Plano.Refresh
                If Plano.Recordset.RecordCount > 0 Then
                    Plano.Recordset.MoveFirst
                    While Not Plano.Recordset.EOF
                        Plano.Recordset.Delete
                        Plano.Recordset.Update
                        Plano.Recordset.MoveNext
                    Wend
                End If
            Else
                Plano.RecordSource = "SELECT * FROM planodecontas WHERE nivel1=" & Plano.Recordset!nivel1 & " AND nivel2=" & Plano.Recordset!nivel2 & " AND nivel3=" & Plano.Recordset!nivel3
                Plano.Refresh
                If Plano.Recordset.RecordCount > 0 Then
                    Plano.Recordset.MoveFirst
                    While Not Plano.Recordset.EOF
                        Plano.Recordset.Delete
                        Plano.Recordset.Update
                        Plano.Recordset.MoveNext
                    Wend
                End If
            End If
        Else
            Plano.RecordSource = "SELECT * FROM planodecontas WHERE nivel1=" & Plano.Recordset!nivel1 & " AND nivel2=" & Plano.Recordset!nivel2
            Plano.Refresh
            If Plano.Recordset.RecordCount > 0 Then
                Plano.Recordset.MoveFirst
                While Not Plano.Recordset.EOF
                    Plano.Recordset.Delete
                    Plano.Recordset.Update
                    Plano.Recordset.MoveNext
                Wend
            End If
        End If
    Else
        Plano.RecordSource = "SELECT * FROM planodecontas WHERE nivel1=" & Plano.Recordset!nivel1
        Plano.Refresh
        If Plano.Recordset.RecordCount > 0 Then
            Plano.Recordset.MoveFirst
            While Not Plano.Recordset.EOF
                Plano.Recordset.Delete
                Plano.Recordset.Update
                Plano.Recordset.MoveNext
            Wend
        End If
    End If
    Command1_Click
End If

Exit Sub
sksdjksdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo sksdjksdk

If Plano.Recordset.AbsolutePosition > 0 Then
   Plano.Recordset.Update
    
End If
Command1_Click
Exit Sub
sksdjksdk:
MsgBox Err.Description
End Sub

Private Sub Combo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Text1(3).SetFocus
End If
End Sub

Private Sub Command1_Click()
On Error GoTo SDKJDFKJDF
    
    TreeView1.Nodes.Clear
    TreeView1.ImageList = ImageList1
    
    Plano.RecordSource = "SELECT * FROM planodecontas WHERE loja = " & Form1.lojaAtual.Recordset!codigo & " AND nivel1 > 0"
    Plano.Refresh
    
    If Plano.Recordset.RecordCount <= 0 Then
        If MsgBox("A loja atual não possui a atualização do plano de contas. Dejas atualizar aguora?", vbYesNo, "DinnamuS- Plano de Contas") = vbYes Then
            Ajusta_PlandoDeContas
            If vErroAjuste = True Then
                Plano.RecordSource = ""
                Carrega_Plano_Antigo
            End If
        Else
            Plano.RecordSource = ""
            Carrega_Plano_Antigo
        End If
    Else
        Plano.RecordSource = ""
        Carrega_Plano_De_Contas
    End If
Exit Sub
SDKJDFKJDF:
MsgBox Err.Description
Resume Next
End Sub

 Function NivelSuperior(cContas As String) As String
         cNivel = ""
         For i = Len(cContas) To 1 Step -1
             cLetra = Mid(cContas, i, 1)
             If cLetra = "." Then
                npos = i - 1
                cNivel = Left(cContas, npos)
                Exit For
             End If
         Next
         NivelSuperior = cNivel
End Function

Function ContaPontos(cContas As String) As Integer
         nPontos = 0
         For i = 1 To Len(cContas)
             cLetra = Mid(cContas, i, 1)
             If cLetra = "." Then
                nPontos = nPontos + 1
             End If
         Next
         ContaPontos = nPontos
End Function

Private Sub Command2_Click()
On Error GoTo sknmfdjkd

ret = relplano.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
relplano.WindowShowPrintSetupBtn = True
relplano.WindowState = crptMaximized
relplano.SelectionFormula = "{planodecontas.loja}=" & Form1.lojaAtual.Recordset!codigo
relplano.Action = 1
relplano.RetrieveDataFiles

Exit Sub
sknmfdjkd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

Command1_Click
End Sub


Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
   If Index <> 3 Then
      SendKeys "{tab}"
   Else
      cmdUpdate.SetFocus
   End If
End If

End Sub

Private Sub Text1_LostFocus(Index As Integer)
If Index = 3 Then
     
   If Trim(UCase(Text1(3))) <> "A" And Trim(UCase(Text1(3))) <> "S" Then
      
      MsgBox "Informação invalida!!!"
      Text1(3).SetFocus
   End If
End If

End Sub

Private Sub TreeView1_Click()
On Error GoTo sjksdjksd
   cItem = TreeView1.SelectedItem.Text
   npos = InStr(cItem, "-")
   cPai = Trim(Mid(cItem, 1, npos - 1))
   
   Plano.RecordSource = "SELECT * FROM PLANODECONTAS WHERE CONTA='" & cPai & "' AND LOJA=" & Form1.lojaAtual.Recordset!codigo
   Plano.Refresh
Exit Sub
sjksdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub TreeView1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Set nodX = TreeView1.SelectedItem
    Set TreeView1.DropHighlight = Nothing
End Sub

Private Sub TreeView1_MouseMove _
(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton Then
        indrag = True
    End If
End Sub

Private Sub TreeView1_DragDrop(Source As Control, X As Single, Y As Single)
    ' If user didn't move mouse or released it over an invalid area.
    If TreeView1.DropHighlight Is Nothing Then
        indrag = False
        Exit Sub
    Else
        ' Set dragged node's parent property to the target node.
        On Error GoTo checkerror ' To prevent circular errors.

Set nodX.Parent = TreeView1.DropHighlight
        Cls
        Print TreeView1.DropHighlight.Text & _
        " is parent of " & nodX.Text
        ' Release the DropHighlight reference.
        Set TreeView1.DropHighlight = Nothing
        indrag = False
        Exit Sub ' Exit if no errors occured.
    End If
 
checkerror:
    ' Define constants to represent Visual Basic errors code.
    Const CircularError = 35614
    If Err.Number = CircularError Then
        Dim msg As String
        msg = "A node can't be made a child of its own children."

' Display the message box with an exclamation mark icon
        ' and with OK and Cancel buttons.
        If MsgBox(msg, vbExclamation & vbOKCancel) = vbOK Then
            ' Release the DropHighlight reference.
            indrag = False
            Set TreeView1.DropHighlight = Nothing
            Exit Sub
        End If
    End If
End Sub

Private Sub TreeView1_DragOver(Source As Control, X As Single, Y As Single, State As Integer)
    Set TreeView1.DropHighlight = TreeView1.HitTest(X, Y)
End Sub

