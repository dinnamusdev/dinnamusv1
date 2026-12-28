VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form BalanceteCaixa 
   Caption         =   "Balancete de Caixa"
   ClientHeight    =   2265
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4305
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   2265
   ScaleWidth      =   4305
   StartUpPosition =   2  'CenterScreen
   Begin Crystal.CrystalReport balancete 
      Left            =   4035
      Top             =   1470
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "balancete.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   660
      Left            =   1035
      TabIndex        =   4
      Top             =   1335
      Width           =   2175
   End
   Begin MSMask.MaskEdBox datai 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   765
      TabIndex        =   2
      Top             =   870
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox dataf 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   2715
      TabIndex        =   3
      Top             =   885
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSDataListLib.DataCombo cbFilial 
      DataField       =   "Filial_mov"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   750
      TabIndex        =   1
      Top             =   510
      Width           =   3435
      _ExtentX        =   6059
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   ""
      BoundColumn     =   ""
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo dcCentroCusto 
      Bindings        =   "BalanceteCaixa.frx":0000
      DataField       =   "cc"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   765
      TabIndex        =   0
      Top             =   150
      Width           =   3450
      _ExtentX        =   6085
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "descricao"
      BoundColumn     =   ""
      Text            =   ""
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "C.Custo"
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
      Index           =   10
      Left            =   75
      TabIndex        =   8
      Top             =   195
      Width           =   675
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Filial:"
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
      Index           =   9
      Left            =   60
      TabIndex        =   7
      Top             =   555
      Width           =   465
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      BackStyle       =   0  'Transparent
      Caption         =   "Até"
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
      Left            =   2145
      TabIndex        =   6
      Top             =   930
      Width           =   285
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00DDECEE&
      BackStyle       =   0  'Transparent
      Caption         =   "De"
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
      Left            =   75
      TabIndex        =   5
      Top             =   870
      Width           =   225
   End
End
Attribute VB_Name = "BalanceteCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo skdjskj
        
If Not IsNumeric(cbFilial.BoundText) Then
    MsgBox "Informe a filial !!!", vbInformation
    Exit Sub
End If
If Not IsDate(datai) Or Not IsDate(dataf) Then
    MsgBox "Informe um intervalo de datas válidas", vbInformation
    Exit Sub
End If
        
LogarRelatorio balancete

balancete.ParameterFields(0) = "@dDataInicial;Date(" & Format(datai, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
balancete.ParameterFields(1) = "@dDataFinal;Date(" & Format(dataf, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
balancete.ParameterFields(2) = "@nLoja;" & PegaLojaDaFilial(cbFilial.BoundText) & ";true"
balancete.ParameterFields(3) = "@nFilial;" & cbFilial.BoundText & ";true"
balancete.ParameterFields(4) = "@cc;" & IIf(IsNull(dcCentroCusto.BoundText), 0, dcCentroCusto.BoundText) & ";true"
balancete.ParameterFields(5) = "NomeCentroCusto;" & dcCentroCusto & ";true"
balancete.Action = 1
       
        
        
        
        Exit Sub
skdjskj:
        MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
        AbrirConexaoUniversal True
        InicializaUI
End Sub
Function InicializaUI() As Boolean
On Error GoTo djdfkjd

If Not Inicializa_Combos Then Exit Function

InicializaUI = True

Exit Function
djdfkjd:
MsgBox Err.Description
End Function

Function Inicializa_Combos() As Boolean
On Error GoTo kdjsdksj

Set cbFilial.RowSource = cnConexaoUniversal.Execute("select * from filial ")
cbFilial.BoundColumn = "CodigoFilial"
cbFilial.ListField = "NomeFilial"

Set dcCentroCusto.RowSource = cnConexaoUniversal.Execute("select * from apagar_centrodecusto where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").value)
dcCentroCusto.BoundColumn = "codigo"
dcCentroCusto.ListField = "nome"



Inicializa_Combos = True

Exit Function
kdjsdksj:
MsgBox Err.Description
End Function


Function PegaLojaDaFilial(nCodigoFilial As Integer) As Integer
On Error GoTo kdjsdksj


Dim nCodigoLoja As Integer


nCodigoLoja = cnConexaoUniversal.Execute("select codigoloja from filial where codigofilial =" & nCodigoFilial).Fields("codigoloja").value


PegaLojaDaFilial = nCodigoLoja
Exit Function
kdjsdksj:
MsgBox Err.Description

End Function
