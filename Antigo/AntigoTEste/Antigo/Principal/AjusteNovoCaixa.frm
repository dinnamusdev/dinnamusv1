VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form AjusteNovoCaixa 
   Caption         =   "Parâmetros para o ajuste do novo caixa."
   ClientHeight    =   3045
   ClientLeft      =   4965
   ClientTop       =   3210
   ClientWidth     =   5805
   Icon            =   "AjusteNovoCaixa.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3045
   ScaleWidth      =   5805
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar pbDias 
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   1800
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Frame Frame2 
      Caption         =   "Caixas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   5505
      Begin VB.TextBox txOBJ 
         Height          =   285
         Left            =   3840
         TabIndex        =   13
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txCod 
         Height          =   285
         Left            =   1200
         TabIndex        =   12
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "ObjCaixa"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2880
         TabIndex        =   11
         Top             =   405
         Width           =   765
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Codcaixa"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   195
         TabIndex        =   10
         Top             =   405
         Width           =   795
      End
   End
   Begin VB.Frame Frame3 
      Height          =   975
      Left            =   120
      TabIndex        =   5
      Top             =   2040
      Width           =   5535
      Begin VB.CommandButton Command1 
         Caption         =   "&Processar"
         Height          =   765
         Left            =   1080
         Picture         =   "AjusteNovoCaixa.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   120
         Width           =   1210
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   3480
         Picture         =   "AjusteNovoCaixa.frx":2C0F
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   150
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   30
         TabIndex        =   6
         Top             =   120
         Width           =   5460
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Período da consulta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5505
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   930
         TabIndex        =   1
         Top             =   345
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   556
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "data"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   3660
         TabIndex        =   2
         Top             =   345
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   556
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "De"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   195
         TabIndex        =   4
         Top             =   405
         Width           =   255
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Até"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2880
         TabIndex        =   3
         Top             =   405
         Width           =   300
      End
   End
   Begin MSAdodcLib.Adodc adoConsulta1 
      Height          =   330
      Left            =   0
      Top             =   1575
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
      RecordSource    =   "select * from dadosorc WHERE codigo IS NULL"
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
   Begin MSAdodcLib.Adodc adoConsulta2 
      Height          =   330
      Left            =   0
      Top             =   1575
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
      RecordSource    =   "select * from abrircaixa WHERE codigo IS NULL"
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
Attribute VB_Name = "AjusteNovoCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
On Error GoTo skjfjd
Dim vDataConsulta As Date
Dim vContador As Currency
Dim vControle As String

If Len(Trim(txCod)) <= 0 Or Len(Trim(txOBJ)) <= 0 Or IsDate(MaskEdBox1) = False Or IsDate(MaskEdBox2) = False Then
    MsgBox "Preencha todos os campos!", vbInformation, "DinnamuS"
    Exit Sub
End If
vDataConsulta = CDate(MaskEdBox1)
vContador = DateDiff("d", vDataConsulta, CDate(MaskEdBox2))
pbDias.Max = CStr(vContador)
vContador = 0
While vDataConsulta <= CDate(MaskEdBox2)
    adoConsulta1.RecordSource = "SELECT * FROM caixa WHERE INICIO = 'S' AND data = '" & CStr(Format(vDataConsulta, "m/d/yy")) & "' AND (CODCAIXA=" & txCod & " OR CODCAIXA is null) AND (objetocaixa=" & txOBJ & " OR objetocaixa is null) AND loja=" & CStr(Form1.lojaAtual.Recordset!codigo)
    adoConsulta1.Refresh
    If adoConsulta1.Recordset.RecordCount > 0 Then
        adoConsulta1.Recordset.MoveFirst
        vControle = RetornaControleCX(IIf(IsNull(adoConsulta1.Recordset!CODCAIXA) = True, txCod, adoConsulta1.Recordset!CODCAIXA), IIf(IsNull(adoConsulta1.Recordset!objetocaixa) = True, txOBJ, adoConsulta1.Recordset!objetocaixa), vDataConsulta, vContador)
        With adoConsulta1.Recordset
            While Not .EOF
                If IsNull(!ControleCx) = True Or Len(Trim(!ControleCx)) <= 0 Then
                    If IsNull(!CODCAIXA) = True Then
                        !CODCAIXA = CInt(txCod)
                    End If
                    If IsNull(!objetocaixa) = True Then
                        !objetocaixa = CInt(txOBJ)
                    End If
                    If IsNull(!ControleCx) = True Then
                        !ControleCx = vControle
                    End If
                    .Update
                    .MoveNext
                Else
                    .MoveNext
                End If
            Wend
        End With
        adoConsulta1.RecordSource = "SELECT * FROM caixa WHERE INICIO = 'P'  AND data = '" & Format(vDataConsulta, "m/d/yy") & "' AND (CODCAIXA=" & txCod & " OR CODCAIXA is null) AND (objetocaixa=" & txOBJ & " OR objetocaixa is null) AND loja=" & Form1.lojaAtual.Recordset!codigo
        adoConsulta1.Refresh
        If adoConsulta1.Recordset.RecordCount > 0 Then
            With adoConsulta1.Recordset
                .MoveFirst
                While Not .EOF
                    If IsNull(!ControleCx) = True Or Len(Trim(!ControleCx)) <= 0 Then
                        If IsNull(!CODCAIXA) = True Then
                            !CODCAIXA = CInt(txCod)
                        End If
                        If IsNull(!objetocaixa) = True Then
                            !objetocaixa = CInt(txOBJ)
                        End If
                        If IsNull(!ControleCx) = True Then
                            !ControleCx = vControle
                        End If
                        .Update
                        .MoveNext
                    Else
                        .MoveNext
                    End If
                Wend
            End With
        End If
        adoConsulta1.RecordSource = "SELECT * FROM dadosorc WHERE recebido = 'S'  AND data = '" & Format(vDataConsulta, "m/d/yy") & "' AND (CODCAIXA=" & txCod & " OR CODCAIXA is null) AND (objetocaixa=" & txOBJ & " OR objetocaixa is null) AND loja=" & Form1.lojaAtual.Recordset!codigo
        adoConsulta1.Refresh
        If adoConsulta1.Recordset.RecordCount > 0 Then
            With adoConsulta1.Recordset
                .MoveFirst
                While Not .EOF
                    If IsNull(!ControleCx) = True Or Len(Trim(!ControleCx)) <= 0 Then
                        If IsNull(!CODCAIXA) = True Then
                            !CODCAIXA = CInt(txCod)
                        End If
                        If IsNull(!objetocaixa) = True Then
                            !objetocaixa = CInt(txOBJ)
                        End If
                        If IsNull(!ControleCx) = True Then
                            !ControleCx = vControle
                        End If
                        .Update
                        .MoveNext
                    Else
                        .MoveNext
                    End If
                Wend
            End With
        End If
        adoConsulta1.RecordSource = "SELECT * FROM abrircaixa WHERE confirmado = 'S'  AND data = '" & Format(vDataConsulta, "m/d/yy") & "' AND (CODCAIXA=" & txCod & " OR CODCAIXA is null) AND (objetocaixa=" & txOBJ & " OR objetocaixa is null) AND loja=" & Form1.lojaAtual.Recordset!codigo
        adoConsulta1.Refresh
        If adoConsulta1.Recordset.RecordCount > 0 Then
            With adoConsulta1.Recordset
                .MoveFirst
                While Not .EOF
                    If IsNull(!ControleCx) = True Or Len(Trim(!ControleCx)) <= 0 Then
                        If IsNull(!CODCAIXA) = True Then
                            !CODCAIXA = CInt(txCod)
                        End If
                        If IsNull(!objetocaixa) = True Then
                            !objetocaixa = CInt(txOBJ)
                        End If
                        If IsNull(!Hora) = True Then
                            !Hora = Time
                        End If
                        !TipoOperacao = "A"
                        If IsNull(!ControleCx) = True Then
                            !ControleCx = vControle
                            .Update
                            adoConsulta2.RecordSource = "SELECT * FROM abrircaixa WHERE codigo is null"
                            adoConsulta2.Refresh
                            adoConsulta2.Recordset.AddNew
                            adoConsulta2.Recordset!Data = !Data
                            adoConsulta2.Recordset!Hora = !Hora
                            adoConsulta2.Recordset!conta = !conta
                            adoConsulta2.Recordset!descricao = !descricao
                            adoConsulta2.Recordset!VALOR = !VALOR
                            adoConsulta2.Recordset!confirmado = !confirmado
                            adoConsulta2.Recordset!TipoOperacao = "F"
                            adoConsulta2.Recordset!Loja = !Loja
                            adoConsulta2.Recordset!CODCAIXA = !CODCAIXA
                            adoConsulta2.Recordset!objetocaixa = !objetocaixa
                            adoConsulta2.Recordset!ControleCx = !ControleCx
                            adoConsulta2.Recordset.Update
                        Else
                            .Update
                        End If
                        .MoveNext
                    Else
                        .MoveNext
                    End If
                Wend
            End With
        End If
        vContador = vContador + 1
        vDataConsulta = DateAdd("d", 1, vDataConsulta)
        pbDias.Value = pbDias.Value + 1
    Else
        vDataConsulta = DateAdd("d", 1, vDataConsulta)
        pbDias.Value = pbDias.Value + 1
    End If
    
Wend

    MsgBox "Ajusto feito com sucesso!", vbInformation, "DinnamuS"

Exit Sub
skjfjd:
MsgBox Err.Description
Resume Next
End Sub

Function RetornaControleCX(Operador_Caixa As Integer, Obj_Caixa As Integer, vDataConst As Date, vNum As Currency) As String

On Error GoTo skdjskdjs
    
    Dim vCodigo As String
    vCodigo = CStr(Form1.lojaAtual.Recordset!codigo) & CStr(Operador_Caixa) & CStr(Obj_Caixa) & CStr(Day(vDataConst)) & CStr(Month(vDataConst)) & Right(CStr(Year(vDataConst)), 2) & CStr(vNum)
    RetornaControleCX = vCodigo
    
Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next
End Function

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Activate()

MaskEdBox1.SetFocus
MaskEdBox1 = Date
MaskEdBox2 = Date
End Sub

Private Sub MaskEdBox1_GotFocus()
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.SelLength = 8
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                MaskEdBox2.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_Change()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_GotFocus()
 MaskEdBox2.Mask = "99/99/99"
  MaskEdBox2.SelLength = 8
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               Command1.SetFocus
            End If
End Sub
