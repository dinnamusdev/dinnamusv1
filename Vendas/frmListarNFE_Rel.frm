VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form frmListarNFE_Rel 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório NFe"
   ClientHeight    =   1905
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4155
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1905
   ScaleWidth      =   4155
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   1575
      Left            =   105
      TabIndex        =   0
      Top             =   165
      Width           =   3930
      Begin Crystal.CrystalReport Visao 
         Left            =   3690
         Top             =   1230
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "relnfe.rpt"
         PrintFileLinesPerPage=   60
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Pesquisar"
         Height          =   345
         Left            =   2625
         TabIndex        =   5
         Top             =   675
         Width           =   930
      End
      Begin MSMask.MaskEdBox mskDataInicio 
         Height          =   345
         Left            =   180
         TabIndex        =   1
         Top             =   660
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   609
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDataFinal 
         Height          =   345
         Left            =   1425
         TabIndex        =   3
         Top             =   675
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   609
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Caption         =   "ATE"
         Height          =   270
         Left            =   1440
         TabIndex        =   4
         Top             =   390
         Width           =   555
      End
      Begin VB.Label Label1 
         Caption         =   "DE"
         Height          =   270
         Left            =   195
         TabIndex        =   2
         Top             =   375
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmListarNFE_Rel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cLista As String

Private Sub Command1_Click()
On Error GoTo dfkjdjk
LogarRelatorio Visao
Visao.ParameterFields(0) = "DataInicial;Date(" & Format(mskDataInicio, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
Visao.ParameterFields(1) = "DataFinal;Date(" & Format(mskDataFinal, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
Visao.ParameterFields(2) = "LISTA;" & cLista & ";True"
Visao.ParameterFields(3) = "Emitente;" & Form1.lojaAtual.Recordset.Fields("cnpj").Value & ";True"
Visao.Action = 2

If Len(Trim(cLista)) > 0 Then
   ' Unload Me
End If
Exit Sub
dfkjdjk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
If Len(Trim(cLista)) > 0 Then
    mskDataInicio = date
    mskDataFinal = date
    Command1_Click
End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

