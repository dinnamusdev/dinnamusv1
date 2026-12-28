VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Form2 
   BackColor       =   &H00000000&
   ClientHeight    =   4455
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   6900
   ControlBox      =   0   'False
   FillStyle       =   0  'Solid
   Icon            =   "telasplit.frx":0000
   LinkTopic       =   "Form2"
   ScaleHeight     =   4455
   ScaleWidth      =   6900
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   270
      Left            =   720
      TabIndex        =   0
      Top             =   585
      Visible         =   0   'False
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   476
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   800
      Top             =   3495
   End
   Begin VB.Label texto 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   330
      Left            =   1605
      TabIndex        =   1
      Top             =   60
      Width           =   4050
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cMensagem As String
Public nLetra As Integer






Private Sub Form_Activate()

        
        cMensagem = "Dinamizando sua Empresa"
        nLetra = 1
        
        'sistema.Recordset.MoveFirst
        'ChDrive (Left(sistema.Recordset!caminho, 1))
        'ChDir (sistema.Recordset!caminho)
            
            '      ProgressBar1.Value = 0
            
End Sub

Private Sub Form_Load()
Timer1.Enabled = True

End Sub

Private Sub Timer1_Timer()
            If nLetra < 40 Then
                If Len(Trim(texto)) < Len(Trim(cMensagem)) Then
                   texto = Left(cMensagem, nLetra)
                End If
                nLetra = nLetra + 1
              
                
                
             
            Else
               
               Timer1.Enabled = False
               Unload Form2
               frmControle.Show 1
               
            End If
            
            
            
            
End Sub
