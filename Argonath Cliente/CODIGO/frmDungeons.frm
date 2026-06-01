VERSION 5.00
Begin VB.Form frmDungeons 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7965
   ClientLeft      =   840
   ClientTop       =   315
   ClientWidth     =   10290
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7965
   ScaleWidth      =   10290
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtDesc 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      ForeColor       =   &H0000FFFF&
      Height          =   2295
      Left            =   6960
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   29
      Top             =   1800
      Width           =   2895
   End
   Begin VB.TextBox txtEnemigos 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      ForeColor       =   &H0000FFFF&
      Height          =   1815
      Left            =   6960
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   28
      Top             =   4680
      Width           =   2895
   End
   Begin VB.CommandButton cmdDungeons 
      Caption         =   "Ver Mapa de ArgOnath"
      Height          =   255
      Left            =   6960
      TabIndex        =   27
      Top             =   6960
      Width           =   2895
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir del Mapa de ArgOnath"
      Height          =   255
      Left            =   6960
      TabIndex        =   26
      Top             =   7440
      Width           =   2895
   End
   Begin VB.Label Label14 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "229"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3360
      TabIndex        =   66
      Top             =   5520
      Width           =   375
   End
   Begin VB.Label Label231 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "231"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5760
      TabIndex        =   65
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label105 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "105"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5760
      TabIndex        =   64
      Top             =   5520
      Width           =   375
   End
   Begin VB.Label Label307 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "307"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   720
      TabIndex        =   63
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label302 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "302"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   720
      TabIndex        =   62
      Top             =   5160
      Width           =   375
   End
   Begin VB.Label Label315 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "315"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1440
      TabIndex        =   61
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label314 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "314"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1440
      TabIndex        =   60
      Top             =   5520
      Width           =   375
   End
   Begin VB.Label Label313 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "313"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1440
      TabIndex        =   59
      Top             =   5160
      Width           =   375
   End
   Begin VB.Label Label310 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "310"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1080
      TabIndex        =   58
      Top             =   4335
      Width           =   375
   End
   Begin VB.Label Label311 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "311"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1440
      TabIndex        =   57
      Top             =   3960
      Width           =   375
   End
   Begin VB.Label Label309 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "309"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1080
      TabIndex        =   56
      Top             =   3960
      Width           =   375
   End
   Begin VB.Label Label308 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "308"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   720
      TabIndex        =   55
      Top             =   3960
      Width           =   375
   End
   Begin VB.Label Label301 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "301"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1080
      TabIndex        =   54
      Top             =   3360
      Width           =   375
   End
   Begin VB.Label Label300 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "300"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   720
      TabIndex        =   53
      Top             =   3360
      Width           =   375
   End
   Begin VB.Label Label305 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "305"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1440
      TabIndex        =   52
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label304 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "304"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1080
      TabIndex        =   51
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label303 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "303"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   720
      TabIndex        =   50
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label240 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "240"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4800
      TabIndex        =   49
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label239 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "239"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4440
      TabIndex        =   48
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label238 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "238"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4440
      TabIndex        =   47
      Top             =   5520
      Width           =   375
   End
   Begin VB.Label Label236 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "236"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4080
      TabIndex        =   46
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label237 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "237"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4080
      TabIndex        =   45
      Top             =   5520
      Width           =   375
   End
   Begin VB.Label Label241 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "241"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4080
      TabIndex        =   44
      Top             =   5160
      Width           =   375
   End
   Begin VB.Label Label232 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "232"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4080
      TabIndex        =   43
      Top             =   3960
      Width           =   375
   End
   Begin VB.Label Label233 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "233"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4440
      TabIndex        =   42
      Top             =   3960
      Width           =   375
   End
   Begin VB.Label Label234 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "234"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4800
      TabIndex        =   41
      Top             =   3960
      Width           =   375
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   $"frmDungeons.frx":0000
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   735
      Left            =   240
      TabIndex        =   40
      Top             =   6960
      Width           =   6135
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Arg"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   48
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   1335
      Left            =   960
      TabIndex        =   39
      Top             =   0
      Width           =   1695
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "On"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   48
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   1335
      Left            =   2640
      TabIndex        =   38
      Top             =   0
      Width           =   1455
   End
   Begin VB.Label Label107 
      BackStyle       =   0  'Transparent
      Caption         =   "ath"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   48
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   1335
      Left            =   3960
      TabIndex        =   37
      Top             =   0
      Width           =   1695
   End
   Begin VB.Label Label139 
      BackStyle       =   0  'Transparent
      Caption         =   "Dungeons y mapas especiales"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   1080
      TabIndex        =   36
      Top             =   1320
      Width           =   4455
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00FFFFFF&
      Height          =   4935
      Left            =   120
      Top             =   1800
      Width           =   6375
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de mapa:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   6960
      TabIndex        =   35
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label lblTipo 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   8160
      TabIndex        =   34
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   7920
      TabIndex        =   33
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Enemigos:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8040
      TabIndex        =   32
      Top             =   4320
      Width           =   855
   End
   Begin VB.Label lblSeguro 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   8160
      TabIndex        =   31
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Mapa seguro:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   6960
      TabIndex        =   30
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "159"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5760
      TabIndex        =   25
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "158"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5760
      TabIndex        =   24
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "157"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5760
      TabIndex        =   23
      Top             =   4680
      Width           =   375
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "156"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5760
      TabIndex        =   22
      Top             =   4080
      Width           =   375
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "155"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4320
      TabIndex        =   21
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "154"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4800
      TabIndex        =   20
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label159 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "230"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3360
      TabIndex        =   19
      Top             =   5160
      Width           =   375
   End
   Begin VB.Label Label158 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "103"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3360
      TabIndex        =   18
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label157 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "104"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4800
      TabIndex        =   17
      Top             =   3360
      Width           =   375
   End
   Begin VB.Label Label156 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "102"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4320
      TabIndex        =   16
      Top             =   3360
      Width           =   375
   End
   Begin VB.Label Label155 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "98"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2280
      TabIndex        =   15
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label154 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "97"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   14
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label153 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "96"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   13
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label152 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "95"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   12
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label151 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "94"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   11
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label150 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "93"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   10
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label149 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "101"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4800
      TabIndex        =   9
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label148 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "100"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4440
      TabIndex        =   8
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label147 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "99"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4080
      TabIndex        =   7
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label146 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "92"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   6
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label145 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "91"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2160
      TabIndex        =   5
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label144 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "90"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2640
      TabIndex        =   4
      Top             =   5400
      Width           =   375
   End
   Begin VB.Label Label143 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "89"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   5400
      Width           =   375
   End
   Begin VB.Label Label142 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "87"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3360
      TabIndex        =   2
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label141 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "88"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3360
      TabIndex        =   1
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label140 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "86"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3360
      TabIndex        =   0
      Top             =   2760
      Width           =   375
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000040C0&
      Height          =   6495
      Left            =   6720
      Top             =   240
      Width           =   3375
   End
End
Attribute VB_Name = "frmDungeons"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdDungeons_Click()
    frmDungeons.Hide
    frmMapa.Show
End Sub

Private Sub cmdSalir_Click()
    frmDungeons.Hide
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = ""
    lblSeguro.Caption = ""
    txtDesc.Text = ""
    txtEnemigos.Text = ""
End Sub

Private Sub Label1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "El Monte del Destino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Los fuegos del Monte del Destino avivan la llama de Mordor. Lugar donde fue forjado el Único y el corazón de la Tierra Negra. No es una zona muy alegre, pocas gentes llegan hasta aquí."
    txtEnemigos.Text = ""
End Sub

Private Sub Label105_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva Maldita"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Se dice que aqui encontró cobijo el lugarteniente de DolGuldur."
    txtEnemigos.Text = "Demonio, Fuego Fatuo, Troll y Mago Malvado"
End Sub


Private Sub Label14_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Abismo de Helm"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "En esta cueva se ha ocultado el pueblo de Eorl cuando había problemas en la Marca y siempre los ha protegido de una muerte o una derrota. Si buscas paz y descanso aquí lo hallarás sin duda. También podrás curar tus heridas y comprar provisiones."
    txtEnemigos.Text = "Ninguno"
End Sub

Private Sub Label140_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Dungeon Newbie"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "El lugar a donde llegan todos los jóvenes que desean convertirse en intrépidos aventureros. Aquí podrán luchar contra criaturas débiles y aprender técnicas y estrategias de ataque."
    txtEnemigos.Text = "Lobos, murciélagos, gallos, hormigas gigantes, escorpiones, serpientes"
End Sub

Private Sub Label141_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Catacumbas Golem"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Estas son las míticas catacumbas donde habita el Gigante de piedra o Golem del que se habla en numerosos cuentos e historias, todo un reto para los aventureros más audaces."
    txtEnemigos.Text = "Golems y trasgos"
End Sub

Private Sub Label142_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Catacumbas Golem"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Estas son las míticas catacumbas donde habita el Gigante de piedra o Golem del que se habla en numerosos cuentos e historias, todo un reto para los aventureros más audaces."
    txtEnemigos.Text = "Duendes, trasgos y ogros"
End Sub

Private Sub Label143_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Dungeon Dragon"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Oscuras y estrechas catacumbas donde vivien los dragones más temibles de la tierra media. Aquí es donde vienen los aventureros en busca de los corazones de Dragón tan valorados."
    txtEnemigos.Text = "Gran Dragón Rojo, medusas"
End Sub
Private Sub Label144_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Dungeon Dragon"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Oscuras y estrechas catacumbas donde vivien los dragones más temibles de la tierra media. Aquí es donde vienen los aventureros en busca de los corazones de Dragón tan valorados."
    txtEnemigos.Text = "Gran Dragón Verde, medusas"
End Sub

Private Sub Label145_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Dungeon Dragon"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Oscuras y estrechas catacumbas donde vivien los dragones más temibles de la tierra media. Aquí es donde vienen los aventureros en busca de los corazones de Dragón tan valorados."
    txtEnemigos.Text = "Gran Dragón Gris, medusas"
End Sub

Private Sub Label146_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Dungeon Dragon"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Oscuras y estrechas catacumbas donde vivien los dragones más temibles de la tierra media. Aquí es donde vienen los aventureros en busca de los corazones de Dragón tan valorados."
    txtEnemigos.Text = "Gran Dragón Azul, medusas"
End Sub

Private Sub Label147_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Minas de Moria"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La mayor y más importante mina de la Tierra Media. Dicen que contiene enormes riquezas, pero hay algo oculto bajo las minas que nadie quiere despertar..."
    txtEnemigos.Text = "Trasgos, trolls"
End Sub

Private Sub Label148_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Minas de Moria"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La mayor y más importante mina de la Tierra Media. Dicen que contiene enormes riquezas, pero hay algo oculto bajo las minas que nadie quiere despertar..."
    txtEnemigos.Text = "Trasgos, trolls y lord trasgos"
End Sub

Private Sub Label149_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Minas de Moria"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La mayor y más importante mina de la Tierra Media. Dicen que contiene enormes riquezas, pero hay algo oculto bajo las minas que nadie quiere despertar... En esta zona podemos encontrar el puente de Khazad-Dum, una gran obra de la ingeniería enana."
    txtEnemigos.Text = "Trasgos"
End Sub

Private Sub Label150_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Caverna del Oeste"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un pasadizo secreto que recorre las tierras del Oeste de norte a sur, comentan que tiene una entrada secreta en Hobbiton, pero no puedo especificarte más."
    txtEnemigos.Text = "Arañas gigantes, Lobos, Ogros y trasgos"
End Sub

Private Sub Label151_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Caverna del Oeste"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un pasadizo secreto que recorre las tierras del Oeste de norte a sur, comentan que tiene una entrada secreta en Hobbiton, pero no puedo especificarte más."
    txtEnemigos.Text = "Lobos y Ogros de Guerra"
End Sub

Private Sub Label152_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Caverna del Oeste"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un pasadizo secreto que recorre las tierras del Oeste de norte a sur, comentan que tiene una entrada secreta en Hobbiton, pero no puedo especificarte más."
    txtEnemigos.Text = "Arañas gigantes, Lobos y trasgos"
End Sub

Private Sub Label153_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Caverna del Oeste"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un pasadizo secreto que recorre las tierras del Oeste de norte a sur, comentan que tiene una entrada secreta en Hobbiton, pero no puedo especificarte más."
    txtEnemigos.Text = "Lobos y Olog Hai"
End Sub

Private Sub Label154_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Caverna del Oeste"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un pasadizo secreto que recorre las tierras del Oeste de norte a sur, comentan que tiene una entrada secreta en Hobbiton, pero no puedo especificarte más."
    txtEnemigos.Text = "Lobos y Jinete Huargo"
End Sub

Private Sub Label155_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Caverna del Oeste"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un pasadizo secreto que recorre las tierras del Oeste de norte a sur, comentan que tiene una entrada secreta en Hobbiton, pero no puedo especificarte más."
    txtEnemigos.Text = "Arañas gigantes, Lobos, Trolls, Jinete Huargo y trasgos"
End Sub

Private Sub Label156_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Torre de Saruman"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La entrada y los pisos de la Torre de Orthanc, centro de Isengard, región donde habita el poderoso mago Saruman el Blanco. Dicen que ahora su juicio y su razón no están tan desarrollados como antaño. Puedes descubrirlo si pasas pos aquella zona."
    txtEnemigos.Text = "Trasgos y demonios"
End Sub

Private Sub Label157_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Torre de Saruman"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Aquí habita Saruman el Blanco con su fiel sirviente Grima, Lengua de Serpiente. Ten cuidado pues sus encantamientos pueden afectarte y llevarte a los abismos de la oscuridad."
    txtEnemigos.Text = "Saruman"
End Sub

Private Sub Label158_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Valar Oscuros"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "En estas cavernas cuenta la leyenda que habita el lado oscuro de algunos Valar y si la maldad se apodera del mundo aparecerán muchos más Valar Oscuros."
    txtEnemigos.Text = "Manwë Oscuro, Varda Oscura, Melian Oscura"
End Sub

Private Sub Label159_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Abismo de Helm"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "En esta cueva se ha ocultado el pueblo de Eorl cuando había problemas en la Marca y siempre los ha protegido de una muerte o una derrota. Si buscas paz y descanso aquí lo hallarás sin duda. También podrás curar tus heridas y comprar provisiones."
    txtEnemigos.Text = "Ninguno"
End Sub

Private Sub Label2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Torre de Sauron"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La Fortaleza del Señor Oscuro. Si has llegado hasta aquí, que los Valar te protejan, pues es un lugar donde solo encontrarás muerte y destrucción. Sauron ronda por sus dominios, de los que no puede salir. ¡Suerte si te encuentras con él!"
    txtEnemigos.Text = "Sauron"
End Sub

Private Sub MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Refugio de Khamul"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Khamul, el segundo de los Nazgul, lugarteniente de DolGuldur, protege esta guarida, su lugar de descanso."
    txtEnemigos.Text = "Golem, Medusa, Gran Dragón Rojo, Sirenas, Barco Fantasma y Trasgos Brujos"
End Sub


Private Sub Label232_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva Troll"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Nadie se adentra en este lugar, porque todos los que entraron nunca salieron, algo oscuro se esconde aquí."
    txtEnemigos.Text = "Trolls, Trasgos, Demonios.."
End Sub

Private Sub Label233_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva Troll"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Nadie se adentra en este lugar, porque todos los que entraron nunca salieron, algo oscuro se esconde aquí."
    txtEnemigos.Text = "Trolls, Trasgos, Demonios.."
End Sub

Private Sub Label234_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva Troll"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Nadie se adentra en este lugar, porque todos los que entraron nunca salieron, algo oscuro se esconde aquí."
    txtEnemigos.Text = "Trolls, Trasgos, Demonios.."
End Sub

Private Sub Label236_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Morada Oscura"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Muerte y destrucción, lograrás entrar, pero es posible que ya no vuelvas a ver la luz del sol... ¡Piénsalo bien antes de entrar!"
    txtEnemigos.Text = "Gran Dragón Rojo, Gran Dragón Azul, Gran Dragón Verde, Gran Dragón Gris, Golems, Medusas y Barco guerrero pirata."
End Sub

Private Sub Label237_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Morada Oscura"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Muerte y destrucción, lograrás entrar, pero es posible que ya no vuelvas a ver la luz del sol... ¡Piénsalo bien antes de entrar!"
    txtEnemigos.Text = "Gran Dragón Rojo, Gran Dragón Azul, Gran Dragón Verde, Gran Dragón Gris, Golems, Medusas y Barco guerrero pirata."
End Sub

Private Sub Label238_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Morada Oscura"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Muerte y destrucción, lograrás entrar, pero es posible que ya no vuelvas a ver la luz del sol... ¡Piénsalo bien antes de entrar!"
    txtEnemigos.Text = "Gran Dragón Rojo, Gran Dragón Azul, Gran Dragón Verde, Gran Dragón Gris, Golems, Medusas y Barco guerrero pirata."
End Sub

Private Sub Label239_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Morada Oscura"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Muerte y destrucción, lograrás entrar, pero es posible que ya no vuelvas a ver la luz del sol... ¡Piénsalo bien antes de entrar!"
    txtEnemigos.Text = "Gran Dragón Rojo, Gran Dragón Azul, Gran Dragón Verde, Gran Dragón Gris, Golems, Medusas y Barco guerrero pirata."
End Sub

Private Sub Label240_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Morada Oscura"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Muerte y destrucción, lograrás entrar, pero es posible que ya no vuelvas a ver la luz del sol... ¡Piénsalo bien antes de entrar!"
    txtEnemigos.Text = "Gran Dragón Rojo, Gran Dragón Azul, Gran Dragón Verde, Gran Dragón Gris, Golems, Medusas y Barco guerrero pirata."
End Sub

Private Sub Label241_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Morada Oscura"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Muerte y destrucción, lograrás entrar, pero es posible que ya no vuelvas a ver la luz del sol... ¡Piénsalo bien antes de entrar!"
    txtEnemigos.Text = "Gran Dragón Rojo, Gran Dragón Azul, Gran Dragón Verde, Gran Dragón Gris, Golems, Medusas y Barco guerrero pirata."
End Sub

Private Sub Label3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva de Smaug"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El dragón más hambriento y feroz de la Tierra Media se encuentra aquí. Muchos codician el tesoro que alberga en su pecho, una colección de gemas, pero pocos han logrado acercarse a la criatura y resistir sus ataques."
    txtEnemigos.Text = "Smaug el Dragón"
End Sub

Private Sub Label303_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Cueva que se generó en la formación de Arda, algunas crearon pasos a traves de las capas inferiores del mundo."
    txtEnemigos.Text = "Ogro líder, Bruja Oscura y Elemental de Fuego."
End Sub

Private Sub Label304_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Cueva que se generó en la formación de Arda, algunas crearon pasos a traves de las capas inferiores del mundo."
    txtEnemigos.Text = "Golem acorazado, Mago oscuro, Ogro líder y Elemental de Fuego."
End Sub

Private Sub Label305_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Cueva que se generó en la formación de Arda, algunas crearon pasos a traves de las capas inferiores del mundo."
    txtEnemigos.Text = "Ogro líder, Bruja Oscura y Elemental de Fuego."
End Sub

Private Sub Label307_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Se dice que de aquí salen todos los demonios, no se sabe aún como se extienden por Ar."
    txtEnemigos.Text = "Demonio del averno y Fuegos Fatuos."
End Sub

Private Sub Label308_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Cueva que se generó en la formación de Arda, algunas crearon pasos a traves de las capas inferiores del mundo."
    txtEnemigos.Text = "Elemental de Fuego, Mago Oscuro y Ogro líder."
End Sub

Private Sub Label309_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Cueva que se generó en la formación de Arda, algunas crearon pasos a traves de las capas inferiores del mundo."
    txtEnemigos.Text = "Elemental de Fuego, Bruja Oscura y Ogro líder."
End Sub

Private Sub Label310_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Cueva que se generó en la formación de Arda, algunas crearon pasos a traves de las capas inferiores del mundo."
    txtEnemigos.Text = "Mago Oscuro, Elemental de fuego y troll del abismo."
End Sub

Private Sub Label311_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Cueva subterránea"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Cueva que se generó en la formación de Arda, algunas crearon pasos a traves de las capas inferiores del mundo."
    txtEnemigos.Text = "Ogro líder, Bruja Oscura y Elemental de Fuego."
End Sub

Private Sub Label302_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Interior de la Fortaleza"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Se dice que aqui habita un oscuro hechicero."
    txtEnemigos.Text = "Medusas, Gran dragón rojo, gran dragón verde, gran dragón azul y gran dragón gris."
End Sub

Private Sub Label300_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Madriguera Trasgo"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Aquí habita una de las razas que siempre han servido a la oscuridad."
    txtEnemigos.Text = "Trasgos."
End Sub

Private Sub Label301_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Madriguera Trasgo"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Aquí habita una de las razas que siempre han servido a la oscuridad."
    txtEnemigos.Text = "Trasgos."
End Sub

Private Sub Label313_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Paso helado subterráneo"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El corazón de la montaña se ha congelado y han surgido nuevas y malignas criaturas."
    txtEnemigos.Text = "Golem helado, Lobo helado, oso helado y medusa guerrera."
End Sub

Private Sub Label314_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Paso helado subterráneo"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El corazón de la montaña se ha congelado y han surgido nuevas y malignas criaturas."
    txtEnemigos.Text = "Lobo helado, oso helado y medusa guerrera."
End Sub

Private Sub Label315_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Paso helado subterráneo"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El corazón de la montaña se ha congelado y han surgido nuevas y malignas criaturas."
    txtEnemigos.Text = "Lobo helado, oso helado y medusa guerrera."
End Sub

Private Sub Label4_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Montaña Solitaria"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "La ciudad más habitada de los enanos se encuentra en el interior de la Montaña Solitaria. Te recibirán con agrado y festejarán tu llegada con cerveza y ricos manjares. Es una ciudad para pasar ratos agradables y hacer una buena fiesta."
    txtEnemigos.Text = "Ninguno"
End Sub

Private Sub Label5_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Senda de los Muertos"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Estas catacumbas están llenas de almas malditas y seres desgraciados que traicionaron la lealtad a su Rey hace miles de años. Hoy en día tratan de acabar con todo aquel que osa despertarlos de su sueño eterno. ¿Te atreves a entrar?"
    txtEnemigos.Text = "No muertos, no muertos invisibles"
End Sub

Private Sub Label6_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mapa de bodas"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Un claro del bosque adornado con flores y bonitos árboles para celebrar la unión en matrimonio mediante un antiguo ritual elfico."
    txtEnemigos.Text = "Ninguno"
End Sub
