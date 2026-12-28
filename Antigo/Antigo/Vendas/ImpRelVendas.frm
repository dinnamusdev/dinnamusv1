VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ImpRelVendas 
   Caption         =   "Relatorio de Orçamentos não Recebidos"
   ClientHeight    =   2775
   ClientLeft      =   5520
   ClientTop       =   3615
   ClientWidth     =   4680
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   2775
   ScaleWidth      =   4680
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   3795
      Top             =   1215
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "C:\Saeg\relOrc2.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "sae.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   360
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "paramrel"
      Top             =   1365
      Visible         =   0   'False
      Width           =   1140
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   540
      Left            =   2655
      TabIndex        =   8
      Top             =   1995
      Width           =   1545
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Imprime"
      Height          =   540
      Left            =   465
      TabIndex        =   7
      Top             =   2010
      Width           =   1545
   End
   Begin VB.Frame Frame1 
      Caption         =   "Destino"
      Height          =   795
      Left            =   975
      TabIndex        =   4
      Top             =   930
      Width           =   2445
      Begin VB.OptionButton Option2 
         Caption         =   "&Impressora"
         Height          =   270
         Left            =   1005
         TabIndex        =   6
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Tela"
         Height          =   270
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   555
      TabIndex        =   1
      Top             =   375
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "data"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   2505
      TabIndex        =   2
      Top             =   390
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   556
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin VB.Label Label2 
      Caption         =   "Até"
      Height          =   285
      Left            =   1935
      TabIndex        =   3
      Top             =   435
      Width           =   540
   End
   Begin VB.Label Label1 
      Caption         =   "De"
      Height          =   285
      Left            =   195
      TabIndex        =   0
      Top             =   435
      Width           =   1065
   End
End
Attribute VB_Name = "ImpRelVendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
            With Data1.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                    .Delete
                    .MoveNext
               Wend
               .AddNew
               Data1.UpdateRecord
               .MoveLast
               .Edit
               !Data1 = MaskEdBox1
               !Data2 = MaskEdBox2
               Data1.UpdateRecord
            End If
            End With
            'CrystalReport1.ReportFileName = Form1.sistema.Recordset!caminho & "\" & "relvenda.rpt"
                CrystalReport1.SelectionFormula = "{dadosorc_1.data}>=date(" & Year(MaskEdBox1) & "," & Month(MaskEdBox1) & "," & Day(MaskEdBox1) & ") and {dadosorc_1.data}<=date(" & Year(MaskEdBox2) & "," & Month(MaskEdBox2) & "," & Day(MaskEdBox2) & ")"
 
            CrystalReport1.RetrieveDataFiles
            CrystalReport1.Action = 1
End Sub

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

