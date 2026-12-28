VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmConsultaFinanceira 
   BorderStyle     =   0  'None
   ClientHeight    =   8145
   ClientLeft      =   0
   ClientTop       =   105
   ClientWidth     =   9990
   LinkTopic       =   "Form3"
   ScaleHeight     =   8145
   ScaleWidth      =   9990
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker dtpHoje 
      Height          =   375
      Left            =   6210
      TabIndex        =   0
      Top             =   780
      Width           =   3795
      _ExtentX        =   6694
      _ExtentY        =   661
      _Version        =   393216
      Format          =   90243072
      CurrentDate     =   38790
   End
   Begin VB.Frame Frame6 
      Height          =   60
      Left            =   -15
      TabIndex        =   28
      Top             =   4710
      Width           =   10215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar"
      Height          =   435
      Left            =   8265
      TabIndex        =   15
      Top             =   7680
      Width           =   1680
   End
   Begin VB.Frame Frame5 
      Height          =   60
      Left            =   -30
      TabIndex        =   14
      Top             =   7605
      Width           =   10215
   End
   Begin VB.Frame Frame4 
      Height          =   60
      Left            =   -30
      TabIndex        =   13
      Top             =   1155
      Width           =   10215
   End
   Begin VB.Frame Frame3 
      Height          =   2805
      Left            =   6735
      TabIndex        =   8
      Top             =   1245
      Width           =   3075
      Begin MSMask.MaskEdBox mskAbertoAVencer 
         Height          =   300
         Left            =   1080
         TabIndex        =   26
         Top             =   810
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   49152
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label12 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Total"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   135
         TabIndex        =   25
         Top             =   810
         Width           =   915
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "A Vencer"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   15
         TabIndex        =   9
         Top             =   105
         Width           =   3075
      End
   End
   Begin VB.Frame Frame2 
      Height          =   2805
      Left            =   3465
      TabIndex        =   6
      Top             =   1230
      Width           =   3075
      Begin MSMask.MaskEdBox mskVencidosAtrasados 
         Height          =   300
         Left            =   1200
         TabIndex        =   22
         Top             =   825
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskVencidosHoje 
         Height          =   300
         Left            =   1200
         TabIndex        =   24
         Top             =   1275
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskTotalVencidos 
         Height          =   300
         Left            =   1200
         TabIndex        =   33
         Top             =   1695
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   0
         ForeColor       =   65535
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label17 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Total"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   34
         Top             =   1695
         Width           =   1020
      End
      Begin VB.Label Label11 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Hoje"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   135
         TabIndex        =   23
         Top             =   1275
         Width           =   1020
      End
      Begin VB.Label Label10 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Atrasados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   135
         TabIndex        =   21
         Top             =   825
         Width           =   1020
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Vencidos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   15
         TabIndex        =   7
         Top             =   105
         Width           =   3075
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2805
      Left            =   150
      TabIndex        =   2
      Top             =   1215
      Width           =   3075
      Begin MSMask.MaskEdBox mskPGAdiantados 
         Height          =   300
         Left            =   1320
         TabIndex        =   16
         Top             =   825
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   16711680
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskPGEmDia 
         Height          =   300
         Left            =   1320
         TabIndex        =   18
         Top             =   1275
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   16711680
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskPGAtrasados 
         Height          =   300
         Left            =   1320
         TabIndex        =   20
         Top             =   1710
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   16711680
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskTotalPG 
         Height          =   300
         Left            =   1320
         TabIndex        =   32
         Top             =   2130
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   0
         ForeColor       =   65535
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label16 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Total"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   150
         TabIndex        =   31
         Top             =   2130
         Width           =   1110
      End
      Begin VB.Label Label9 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Atrasados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   165
         TabIndex        =   19
         Top             =   1710
         Width           =   1110
      End
      Begin VB.Label Label8 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Em Dia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   165
         TabIndex        =   17
         Top             =   1275
         Width           =   1110
      End
      Begin VB.Label Label7 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Adiantados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   165
         TabIndex        =   12
         Top             =   825
         Width           =   1110
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Pagos Hoje"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   15
         TabIndex        =   5
         Top             =   90
         Width           =   3075
      End
   End
   Begin MSComCtl2.MonthView CALENDARIO 
      Height          =   2670
      Left            =   570
      TabIndex        =   1
      Top             =   4890
      Width           =   8790
      _ExtentX        =   15505
      _ExtentY        =   4710
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   0
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MonthColumns    =   3
      MonthBackColor  =   12648447
      MultiSelect     =   -1  'True
      ShowToday       =   0   'False
      StartOfWeek     =   90243073
      TitleBackColor  =   0
      TitleForeColor  =   16777215
      TrailingForeColor=   8421504
      CurrentDate     =   36892
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Click 2(duas) vezes no dias em NEGRITO e observe o detalhamento "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   585
      TabIndex        =   30
      Top             =   7665
      Width           =   7005
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Click nos valores acima para observar o detalhamento."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   165
      TabIndex        =   29
      Top             =   4035
      Width           =   7005
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   105
      Left            =   -885
      TabIndex        =   27
      Top             =   4275
      Width           =   10890
   End
   Begin VB.Label lblDia 
      Alignment       =   1  'Right Justify
      BackColor       =   &H0080FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   -135
      TabIndex        =   11
      Top             =   780
      Width           =   10200
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      Caption         =   "CALENDÁRIO DE DOCUMENTOS A VENCER"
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
      Height          =   315
      Left            =   -195
      TabIndex        =   10
      Top             =   4395
      Width           =   10260
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Agenda de Compromissos Financeiros"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   675
      Left            =   90
      TabIndex        =   4
      Top             =   90
      Width           =   9855
   End
   Begin VB.Label Label1 
      BackColor       =   &H00000000&
      Caption         =   "Label1"
      Height          =   780
      Left            =   -90
      TabIndex        =   3
      Top             =   15
      Width           =   10110
   End
End
Attribute VB_Name = "frmConsultaFinanceira"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CALENDARIO_DateDblClick(ByVal DateDblClicked As Date)
        MontaGridDetalhes DateDblClicked, 7, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString, DateDblClicked
End Sub

Private Sub CALENDARIO_GetDayBold(ByVal StartDate As Date, ByVal Count As Integer, State() As Boolean)
 
Dim rst_Dias As New ADODB.Recordset
Set rst_Dias = DiaDocumentos_Aberto(StartDate, StartDate + Count, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString)
 
With rst_Dias
     If .RecordCount > 0 Then
     .MoveFirst
     While Not .EOF
               State(!vencimento - StartDate) = True
               .MoveNext
     Wend
     End If
End With
  
End Sub



 
Private Sub Command1_Click()
 Unload Me
End Sub
Function MarcaDiaVencidosEmNegrito(rstDias As ADODB.Recordset) As Boolean
On Error GoTo skdjskds


With rstDias
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                    
                   CALENDARIO.DayBold(!vencimento) = True
                    
                  .MoveNext
        Wend
     End If
End With

MarcaDiaVencidosEmNegrito = True
Exit Function
skdjskds:
MsgBox Err.Description
End Function

Private Sub Command2_Click()
CALENDARIO.DayBold(date - 1) = True
CALENDARIO.DayBold(date + 1) = True

End Sub


Private Sub dtpHoje_CloseUp()
dtpHoje_LostFocus
End Sub

Private Sub dtpHoje_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
   CALENDARIO.SetFocus
End If
End Sub

Private Sub dtpHoje_LostFocus()
On errro GoTo asdajsdkas

MontaResumoCampos dtpHoje.Value, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

 
Exit Sub
asdajsdkas:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskdjks

Dim clValores As New Collection
'lblDia = DiaDaSemana(Date, Form1.lojaAtual.Recordset!Cidade) & "  "

MontaResumoCampos date, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

dtpHoje.Value = date
 
Exit Sub
skdjskdjks:
MsgBox Err.Description

End Sub

Private Sub Form_Load()
On Error Resume Next

nRet = VerificaAcesso("AgendaFinanceira")
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
CALENDARIO.Value = date

End Sub
Function MontaResumoCampos(dData As Date, nLoja As Integer, cStringConn As String)
On Error GoTo dkjskdj

Set clValores = Consulta_Financeiras(dData, nLoja, cStringConn)

mskPGEmDia = clValores.Item(1)
mskPGAdiantados = clValores.Item(2)
mskPGAtrasados = clValores.Item(3)

mskTotalPG = CCur(mskPGEmDia) + CCur(mskPGAdiantados) + CCur(mskPGAtrasados)

mskVencidosAtrasados = clValores(4)
mskVencidosHoje = clValores(5)

mskTotalVencidos = CCur(mskVencidosAtrasados) + CCur(mskVencidosHoje)

mskAbertoAVencer = clValores(6)

 

Exit Function
dkjskdj:
MsgBox Err.Description

End Function
Function MontaGridDetalhes(dData As Date, nTipo As Integer, nLoja As Integer, cStringConn As String, Optional dVencimento As Date) As Boolean

On Error GoTo sdkdaksdjaks
Dim cNomeConsulta As String

If nTipo = 1 Then
   cNomeConsulta = "PAGO HOJE " & dData & "- no Dia do Vencimento"
ElseIf nTipo = 2 Then
     cNomeConsulta = "PAGO HOJE " & dData & "- Atrasados"
ElseIf nTipo = 3 Then
       cNomeConsulta = "PAGO HOJE " & dData & " - Adiantado"
ElseIf nTipo = 4 Then
       cNomeConsulta = "VENCIDOS - atrasados"
ElseIf nTipo = 5 Then
       cNomeConsulta = "VENCIDOS - Hoje " & dData
ElseIf nTipo = 6 Then
       cNomeConsulta = "A VENCER"
ElseIf nTipo = 7 Then
       cNomeConsulta = "EM ABERTO - DO DIA " & dVencimento
       nTipo = 5
End If
Set frmConsultaDetalhesCompromisso.dbgDetalhes.DataSource = Consulta_Financeiras_Detalhada(nTipo, dData, nLoja, cStringConn)
frmConsultaDetalhesCompromisso.lblMensagem = cNomeConsulta
frmConsultaDetalhesCompromisso.cSelectionFormula = Consulta_Financeiras_Crystal(nTipo, dData, nLoja)
frmConsultaDetalhesCompromisso.cLegendaRelatorio = cNomeConsulta
frmConsultaDetalhesCompromisso.Show 1


MontaGridDetalhes = True

Exit Function
sdkdaksdjaks:
MsgBox Err.Description

End Function
 
 
 
Private Sub mskAbertoAVencer_GotFocus()
CALENDARIO.SetFocus

MontaGridDetalhes dtpHoje.Value, 6, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

End Sub

Private Sub mskPGAdiantados_GotFocus()
CALENDARIO.SetFocus
MontaGridDetalhes dtpHoje.Value, 3, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

End Sub

 
 
Private Sub mskPGAtrasados_GotFocus()
CALENDARIO.SetFocus
MontaGridDetalhes dtpHoje.Value, 2, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

End Sub

Private Sub mskPGEmDia_GotFocus()
CALENDARIO.SetFocus
MontaGridDetalhes dtpHoje.Value, 1, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

End Sub

Private Sub mskVencidosAtrasados_GotFocus()
CALENDARIO.SetFocus
MontaGridDetalhes dtpHoje.Value, 4, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

End Sub

Private Sub mskVencidosHoje_GotFocus()
CALENDARIO.SetFocus
MontaGridDetalhes dtpHoje.Value, 5, Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString

End Sub
