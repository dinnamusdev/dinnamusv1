VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmProgramaCaracterGrafico 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Programação do Caracter Gráfico para Autenticação"
   ClientHeight    =   4515
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6285
   FillColor       =   &H00404040&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   6285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdLimpaCaracter 
      Caption         =   "&Limpar Caracter"
      Height          =   375
      Left            =   3360
      TabIndex        =   36
      Top             =   4080
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      Caption         =   "Valor Coordenadas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   120
      TabIndex        =   38
      Top             =   3360
      Width           =   6015
      Begin VB.Label lblValorCoordenadas 
         AutoSize        =   -1  'True
         Caption         =   "Label"
         Height          =   195
         Left            =   180
         TabIndex        =   39
         Top             =   285
         Width           =   390
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2040
      TabIndex        =   35
      Top             =   4080
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4800
      TabIndex        =   37
      Top             =   4080
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      Caption         =   "Desenho do Caracter"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3180
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6015
      Begin VB.Frame Frame1 
         Height          =   2325
         Left            =   1080
         TabIndex        =   10
         Top             =   600
         Width           =   4530
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   11
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   1
            Left            =   120
            TabIndex        =   12
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   2
            Left            =   120
            TabIndex        =   13
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   3
            Left            =   120
            TabIndex        =   14
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   15
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   5
            Left            =   120
            TabIndex        =   16
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   17
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   7
            Left            =   120
            TabIndex        =   18
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   8
            Left            =   360
            TabIndex        =   19
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   9
            Left            =   360
            TabIndex        =   20
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   10
            Left            =   360
            TabIndex        =   21
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   11
            Left            =   360
            TabIndex        =   22
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   12
            Left            =   360
            TabIndex        =   23
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   13
            Left            =   360
            TabIndex        =   24
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   14
            Left            =   360
            TabIndex        =   25
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   15
            Left            =   360
            TabIndex        =   26
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   16
            Left            =   600
            TabIndex        =   27
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   17
            Left            =   600
            TabIndex        =   28
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   18
            Left            =   600
            TabIndex        =   29
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   19
            Left            =   600
            TabIndex        =   30
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   20
            Left            =   600
            TabIndex        =   31
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   21
            Left            =   600
            TabIndex        =   32
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   22
            Left            =   600
            TabIndex        =   33
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   23
            Left            =   600
            TabIndex        =   34
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   24
            Left            =   840
            TabIndex        =   40
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   25
            Left            =   840
            TabIndex        =   41
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   26
            Left            =   840
            TabIndex        =   42
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   27
            Left            =   840
            TabIndex        =   43
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   28
            Left            =   840
            TabIndex        =   44
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   29
            Left            =   840
            TabIndex        =   45
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   30
            Left            =   840
            TabIndex        =   46
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   31
            Left            =   840
            TabIndex        =   47
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   32
            Left            =   1080
            TabIndex        =   48
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   33
            Left            =   1080
            TabIndex        =   49
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   34
            Left            =   1080
            TabIndex        =   50
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   35
            Left            =   1080
            TabIndex        =   51
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   36
            Left            =   1080
            TabIndex        =   52
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   37
            Left            =   1080
            TabIndex        =   53
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   38
            Left            =   1080
            TabIndex        =   54
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   39
            Left            =   1080
            TabIndex        =   55
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   40
            Left            =   1320
            TabIndex        =   56
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   41
            Left            =   1320
            TabIndex        =   57
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   42
            Left            =   1320
            TabIndex        =   58
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   43
            Left            =   1320
            TabIndex        =   59
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   44
            Left            =   1320
            TabIndex        =   60
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   45
            Left            =   1320
            TabIndex        =   61
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   46
            Left            =   1320
            TabIndex        =   62
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   47
            Left            =   1320
            TabIndex        =   63
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   48
            Left            =   1560
            TabIndex        =   64
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   49
            Left            =   1560
            TabIndex        =   65
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   50
            Left            =   1560
            TabIndex        =   66
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   51
            Left            =   1560
            TabIndex        =   67
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   52
            Left            =   1560
            TabIndex        =   68
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   53
            Left            =   1560
            TabIndex        =   69
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   54
            Left            =   1560
            TabIndex        =   70
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   55
            Left            =   1560
            TabIndex        =   71
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   56
            Left            =   1800
            TabIndex        =   72
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   57
            Left            =   1800
            TabIndex        =   73
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   58
            Left            =   1800
            TabIndex        =   74
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   59
            Left            =   1800
            TabIndex        =   75
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   60
            Left            =   1800
            TabIndex        =   76
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   61
            Left            =   1800
            TabIndex        =   77
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   62
            Left            =   1800
            TabIndex        =   78
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   63
            Left            =   1800
            TabIndex        =   79
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   64
            Left            =   2040
            TabIndex        =   80
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   65
            Left            =   2040
            TabIndex        =   81
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   66
            Left            =   2040
            TabIndex        =   82
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   67
            Left            =   2040
            TabIndex        =   83
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   68
            Left            =   2040
            TabIndex        =   84
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   69
            Left            =   2040
            TabIndex        =   85
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   70
            Left            =   2040
            TabIndex        =   86
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   71
            Left            =   2040
            TabIndex        =   87
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   72
            Left            =   2280
            TabIndex        =   88
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   73
            Left            =   2280
            TabIndex        =   89
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   74
            Left            =   2280
            TabIndex        =   90
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   75
            Left            =   2280
            TabIndex        =   91
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   76
            Left            =   2280
            TabIndex        =   92
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   77
            Left            =   2280
            TabIndex        =   93
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   78
            Left            =   2280
            TabIndex        =   94
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   79
            Left            =   2280
            TabIndex        =   95
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   80
            Left            =   2520
            TabIndex        =   96
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   81
            Left            =   2520
            TabIndex        =   97
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   82
            Left            =   2520
            TabIndex        =   98
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   83
            Left            =   2520
            TabIndex        =   99
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   84
            Left            =   2520
            TabIndex        =   100
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   85
            Left            =   2520
            TabIndex        =   101
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   86
            Left            =   2520
            TabIndex        =   102
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   87
            Left            =   2520
            TabIndex        =   103
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   88
            Left            =   2760
            TabIndex        =   104
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   89
            Left            =   2760
            TabIndex        =   105
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   90
            Left            =   2760
            TabIndex        =   106
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   91
            Left            =   2760
            TabIndex        =   107
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   92
            Left            =   2760
            TabIndex        =   108
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   93
            Left            =   2760
            TabIndex        =   109
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   94
            Left            =   2760
            TabIndex        =   110
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   95
            Left            =   2760
            TabIndex        =   111
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   96
            Left            =   3000
            TabIndex        =   112
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   97
            Left            =   3000
            TabIndex        =   113
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   98
            Left            =   3000
            TabIndex        =   114
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   99
            Left            =   3000
            TabIndex        =   115
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   100
            Left            =   3000
            TabIndex        =   116
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   101
            Left            =   3000
            TabIndex        =   117
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   102
            Left            =   3000
            TabIndex        =   118
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   103
            Left            =   3000
            TabIndex        =   119
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   104
            Left            =   3240
            TabIndex        =   120
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   105
            Left            =   3240
            TabIndex        =   121
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   106
            Left            =   3240
            TabIndex        =   122
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   107
            Left            =   3240
            TabIndex        =   123
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   108
            Left            =   3240
            TabIndex        =   124
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   109
            Left            =   3240
            TabIndex        =   125
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   110
            Left            =   3240
            TabIndex        =   126
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   111
            Left            =   3240
            TabIndex        =   127
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   112
            Left            =   3480
            TabIndex        =   128
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   113
            Left            =   3480
            TabIndex        =   129
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   114
            Left            =   3480
            TabIndex        =   130
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   115
            Left            =   3480
            TabIndex        =   131
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   116
            Left            =   3480
            TabIndex        =   132
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   117
            Left            =   3480
            TabIndex        =   133
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   118
            Left            =   3480
            TabIndex        =   134
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   119
            Left            =   3480
            TabIndex        =   135
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   120
            Left            =   3720
            TabIndex        =   136
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   121
            Left            =   3720
            TabIndex        =   137
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   122
            Left            =   3720
            TabIndex        =   138
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   123
            Left            =   3720
            TabIndex        =   139
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   124
            Left            =   3720
            TabIndex        =   140
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   125
            Left            =   3720
            TabIndex        =   141
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   126
            Left            =   3720
            TabIndex        =   142
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   127
            Left            =   3720
            TabIndex        =   143
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   128
            Left            =   3960
            TabIndex        =   144
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   129
            Left            =   3960
            TabIndex        =   145
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   130
            Left            =   3960
            TabIndex        =   146
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   131
            Left            =   3960
            TabIndex        =   147
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   132
            Left            =   3960
            TabIndex        =   148
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   133
            Left            =   3960
            TabIndex        =   149
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   134
            Left            =   3960
            TabIndex        =   150
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   135
            Left            =   3960
            TabIndex        =   151
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   136
            Left            =   4200
            TabIndex        =   152
            Top             =   240
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "      "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   137
            Left            =   4200
            TabIndex        =   153
            Top             =   480
            Width           =   225
            _Version        =   65536
            _ExtentX        =   397
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   138
            Left            =   4200
            TabIndex        =   154
            Top             =   720
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   139
            Left            =   4200
            TabIndex        =   155
            Top             =   960
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   140
            Left            =   4200
            TabIndex        =   156
            Top             =   1200
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   141
            Left            =   4200
            TabIndex        =   157
            Top             =   1440
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   142
            Left            =   4200
            TabIndex        =   158
            Top             =   1680
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCheck SSCheck1 
            Height          =   255
            Index           =   143
            Left            =   4200
            TabIndex        =   159
            Top             =   1920
            Width           =   240
            _Version        =   65536
            _ExtentX        =   423
            _ExtentY        =   450
            _StockProps     =   78
            ForeColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "1    2    3    4   5   6   7   8   9   10 11 12 13  14 15 16 17  18"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   8
         Left            =   1260
         TabIndex        =   9
         Top             =   435
         Width           =   4230
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "BIT7 - 128"
         Height          =   195
         Left            =   240
         TabIndex        =   8
         Top             =   2520
         Width           =   750
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "BIT6 -  64"
         Height          =   195
         Left            =   240
         TabIndex        =   7
         Top             =   2280
         Width           =   705
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         Caption         =   "BIT5 -  32"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   2040
         Width           =   705
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         Caption         =   "BIT4 -  16"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1800
         Width           =   705
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         Caption         =   "BIT3 -   8"
         Height          =   195
         Left            =   240
         TabIndex        =   4
         Top             =   1560
         Width           =   660
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "BIT2 -   4"
         Height          =   195
         Left            =   240
         TabIndex        =   3
         Top             =   1320
         Width           =   660
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "BIT1 -   2"
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   1080
         Width           =   660
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "BIT0 -   1"
         Height          =   195
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   660
      End
   End
End
Attribute VB_Name = "frmProgramaCaracterGrafico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdAtualizar_Click()
    Dim Parametros As String
    
    Parametros = MontaParametrosCaracter()
    
    lblValorCoordenadas.Caption = Parametros
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdLimpaCaracter_Click()
    Call LimpaCaracter
End Sub

Private Sub cmdOK_Click()
    Dim Parametros As String
    
    Parametros = MontaParametrosCaracter()
    Retorno = Bematech_FI_ProgramaCaracterAutenticacao(Parametros)
    Call VerificaRetornoImpressora("", "", "Programação do Caracter Gráfico para Autenticação")
    Unload Me
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmProgramaCaracterGrafico)
    lblValorCoordenadas.Caption = MontaParametrosCaracter
End Sub

Public Function MontaParametrosCaracter() As String
    Dim Parametros As String
    Dim ValorCoordenadas As Integer

    'Bit0 da coluna 1
    If SSCheck1(0).Value = True Then ValorCoordenadas = 1 ''End If
    'Bit1 da coluna 1
    If SSCheck1(1).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2 ''End If
    'Bit2 da coluna 1
    If SSCheck1(2).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 1
    If SSCheck1(3).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 1
    If SSCheck1(4).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 1
    If SSCheck1(5).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 1
    If SSCheck1(6).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 1
    If SSCheck1(7).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 1
    Parametros = Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 2
    If SSCheck1(8).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 2
    If SSCheck1(9).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 2
    If SSCheck1(10).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 2
    If SSCheck1(11).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 2
    If SSCheck1(12).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 2
    If SSCheck1(13).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 2
    If SSCheck1(14).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 2
    If SSCheck1(15).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 2
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 3
    If SSCheck1(16).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 3
    If SSCheck1(17).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 3
    If SSCheck1(18).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 3
    If SSCheck1(19).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 3
    If SSCheck1(20).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 3
    If SSCheck1(21).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 3
    If SSCheck1(22).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 3
    If SSCheck1(23).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 3
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 4
    If SSCheck1(24).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 4
    If SSCheck1(25).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 4
    If SSCheck1(26).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 4
    If SSCheck1(27).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 4
    If SSCheck1(28).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 4
    If SSCheck1(29).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 4
    If SSCheck1(30).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 4
    If SSCheck1(31).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 4
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 5
    If SSCheck1(32).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 5
    If SSCheck1(33).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 5
    If SSCheck1(34).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 5
    If SSCheck1(35).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 5
    If SSCheck1(36).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 5
    If SSCheck1(37).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 5
    If SSCheck1(38).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 5
    If SSCheck1(39).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 5
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 6
    If SSCheck1(40).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 6
    If SSCheck1(41).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 6
    If SSCheck1(42).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 6
    If SSCheck1(43).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 6
    If SSCheck1(44).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 6
    If SSCheck1(45).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 6
    If SSCheck1(46).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 6
    If SSCheck1(47).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 6
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 7
    If SSCheck1(48).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 7
    If SSCheck1(49).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 7
    If SSCheck1(50).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 7
    If SSCheck1(51).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 7
    If SSCheck1(52).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 7
    If SSCheck1(53).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 7
    If SSCheck1(54).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 7
    If SSCheck1(55).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 7
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 8
    If SSCheck1(56).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 8
    If SSCheck1(57).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 8
    If SSCheck1(58).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 8
    If SSCheck1(59).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 8
    If SSCheck1(60).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 8
    If SSCheck1(61).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 8
    If SSCheck1(62).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 8
    If SSCheck1(63).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 8
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 9
    If SSCheck1(64).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 9
    If SSCheck1(65).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 9
    If SSCheck1(66).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 9
    If SSCheck1(67).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 9
    If SSCheck1(68).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 9
    If SSCheck1(69).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 9
    If SSCheck1(70).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 9
    If SSCheck1(71).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 9
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 10
    If SSCheck1(72).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 10
    If SSCheck1(73).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 10
    If SSCheck1(74).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 10
    If SSCheck1(75).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 10
    If SSCheck1(76).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 10
    If SSCheck1(77).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 10
    If SSCheck1(78).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 10
    If SSCheck1(79).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 10
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 11
    If SSCheck1(80).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 11
    If SSCheck1(81).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 11
    If SSCheck1(82).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 11
    If SSCheck1(83).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 11
    If SSCheck1(84).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 11
    If SSCheck1(85).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 11
    If SSCheck1(86).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 11
    If SSCheck1(87).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 11
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 12
    If SSCheck1(88).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 12
    If SSCheck1(89).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: ''End If
    'Bit2 da coluna 12
    If SSCheck1(90).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: ''End If
    'Bit3 da coluna 12
    If SSCheck1(91).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: ''End If
    'Bit4 da coluna 12
    If SSCheck1(92).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: ''End If
    'Bit5 da coluna 12
    If SSCheck1(93).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: ''End If
    'Bit6 da coluna 12
    If SSCheck1(94).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: ''End If
    'Bit7 da coluna 12
    If SSCheck1(95).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: ''End If
    'Parâmetro 12
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 13
    If SSCheck1(96).Value = True Then: ValorCoordenadas = 1: ''End If
    'Bit1 da coluna 13
    If SSCheck1(97).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: 'End If
    'Bit2 da coluna 13
    If SSCheck1(98).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: 'End If
    'Bit3 da coluna 13
    If SSCheck1(99).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: 'End If
    'Bit4 da coluna 13
    If SSCheck1(100).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: 'End If
    'Bit5 da coluna 13
    If SSCheck1(101).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: 'End If
    'Bit6 da coluna 13
    If SSCheck1(102).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: 'End If
    'Bit7 da coluna 13
    If SSCheck1(103).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: 'End If
    'Parâmetro 13
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 14
    If SSCheck1(104).Value = True Then: ValorCoordenadas = 1: 'End If
    'Bit1 da coluna 14
    If SSCheck1(105).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: 'End If
    'Bit2 da coluna 14
    If SSCheck1(106).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: 'End If
    'Bit3 da coluna 14
    If SSCheck1(107).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: 'End If
    'Bit4 da coluna 14
    If SSCheck1(107).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: 'End If
    'Bit5 da coluna 14
    If SSCheck1(109).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: 'End If
    'Bit6 da coluna 14
    If SSCheck1(110).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: 'End If
    'Bit7 da coluna 14
    If SSCheck1(111).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: 'End If
    'Parâmetro 14
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 15
    If SSCheck1(112).Value = True Then: ValorCoordenadas = 1: 'End If
    'Bit1 da coluna 15
    If SSCheck1(113).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: 'End If
    'Bit2 da coluna 15
    If SSCheck1(114).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: 'End If
    'Bit3 da coluna 15
    If SSCheck1(115).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: 'End If
    'Bit4 da coluna 15
    If SSCheck1(116).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: 'End If
    'Bit5 da coluna 15
    If SSCheck1(117).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: 'End If
    'Bit6 da coluna 15
    If SSCheck1(118).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: 'End If
    'Bit7 da coluna 15
    If SSCheck1(119).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: 'End If
    'Parâmetro 15
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 16
    If SSCheck1(120).Value = True Then: ValorCoordenadas = 1: 'End If
    'Bit1 da coluna 16
    If SSCheck1(121).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: 'End If
    'Bit2 da coluna 16
    If SSCheck1(122).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: 'End If
    'Bit3 da coluna 16
    If SSCheck1(123).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: 'End If
    'Bit4 da coluna 16
    If SSCheck1(124).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: 'End If
    'Bit5 da coluna 16
    If SSCheck1(125).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: 'End If
    'Bit6 da coluna 16
    If SSCheck1(126).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: 'End If
    'Bit7 da coluna 16
    If SSCheck1(127).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: 'End If
    'Parâmetro 16
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 17
    If SSCheck1(128).Value = True Then: ValorCoordenadas = 1: 'End If
    'Bit1 da coluna 17
    If SSCheck1(129).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: 'End If
    'Bit2 da coluna 17
    If SSCheck1(130).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: 'End If
    'Bit3 da coluna 17
    If SSCheck1(131).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: 'End If
    'Bit4 da colun2 17
    If SSCheck1(132).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: 'End If
    'Bit5 da coluna 17
    If SSCheck1(133).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: 'End If
    'Bit6 da coluna 17
    If SSCheck1(134).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: 'End If
    'Bit7 da coluna 17
    If SSCheck1(135).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: 'End If
    'Parâmetro 17
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")
    
    ValorCoordenadas = 0
    
    'Bit0 da coluna 18
    If SSCheck1(136).Value = True Then: ValorCoordenadas = 1: 'End If
    'Bit1 da coluna 18
    If SSCheck1(137).Value = True Then: ValorCoordenadas = ValorCoordenadas + 2: 'End If
    'Bit2 da coluna 18
    If SSCheck1(138).Value = True Then: ValorCoordenadas = ValorCoordenadas + 4: 'End If
    'Bit3 da coluna 18
    If SSCheck1(139).Value = True Then: ValorCoordenadas = ValorCoordenadas + 8: 'End If
    'Bit4 da coluna 18
    If SSCheck1(140).Value = True Then: ValorCoordenadas = ValorCoordenadas + 16: 'End If
    'Bit5 da coluna 18
    If SSCheck1(141).Value = True Then: ValorCoordenadas = ValorCoordenadas + 32: 'End If
    'Bit6 da coluna 18
    If SSCheck1(142).Value = True Then: ValorCoordenadas = ValorCoordenadas + 64: 'End If
    'Bit7 da coluna 18
    If SSCheck1(143).Value = True Then: ValorCoordenadas = ValorCoordenadas + 128: 'End If
    'Parâmetro 18
    Parametros = Parametros & "," & Format(Str(ValorCoordenadas), "000")

    MontaParametrosCaracter = Parametros
End Function


Private Sub SSCheck1_Click(Index As Integer, Value As Integer)
    Dim Parametros As String
    
    Parametros = MontaParametrosCaracter()
    
    lblValorCoordenadas.Caption = Parametros

End Sub

Private Sub LimpaCaracter()

    Dim Index As Integer

    For Index = 0 To 143
        SSCheck1(Index).Value = False
    Next
End Sub
