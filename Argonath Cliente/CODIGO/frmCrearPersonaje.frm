VERSION 5.00
Begin VB.Form frmCrearPersonaje 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmCrearPersonaje.frx":0000
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   ShowInTaskbar   =   0   'False
   WindowState     =   2  'Maximized
   Begin VB.Timer tmrHogar 
      Interval        =   100
      Left            =   7680
      Top             =   120
   End
   Begin VB.CommandButton cmdFuerzamas 
      Caption         =   "+"
      Height          =   195
      Left            =   9720
      TabIndex        =   43
      Top             =   840
      Width           =   255
   End
   Begin VB.CommandButton cmdFuerzamenos 
      Caption         =   "-"
      Height          =   195
      Left            =   9360
      TabIndex        =   42
      Top             =   840
      Width           =   255
   End
   Begin VB.CommandButton cmdAgilidadmas 
      Caption         =   "+"
      Height          =   195
      Left            =   9720
      TabIndex        =   41
      Top             =   1320
      Width           =   255
   End
   Begin VB.CommandButton cmdAgilidadmenos 
      Caption         =   "-"
      Height          =   195
      Left            =   9360
      TabIndex        =   40
      Top             =   1320
      Width           =   255
   End
   Begin VB.CommandButton cmdInteligenciamas 
      Caption         =   "+"
      Height          =   195
      Left            =   9720
      TabIndex        =   39
      Top             =   1800
      Width           =   255
   End
   Begin VB.CommandButton cmdInteligenciamenos 
      Caption         =   "-"
      Height          =   195
      Left            =   9360
      TabIndex        =   38
      Top             =   1800
      Width           =   255
   End
   Begin VB.CommandButton cmdCarismamas 
      Caption         =   "+"
      Height          =   195
      Left            =   9720
      TabIndex        =   37
      Top             =   2280
      Width           =   255
   End
   Begin VB.CommandButton cmdCarismamenos 
      Caption         =   "-"
      Height          =   195
      Left            =   9360
      TabIndex        =   36
      Top             =   2280
      Width           =   255
   End
   Begin VB.CommandButton cmdConstitucionmas 
      Caption         =   "+"
      Height          =   195
      Left            =   9720
      TabIndex        =   35
      Top             =   2760
      Width           =   255
   End
   Begin VB.CommandButton cmdConstitucionmenos 
      Caption         =   "-"
      Height          =   195
      Left            =   9360
      TabIndex        =   34
      Top             =   2760
      Width           =   255
   End
   Begin VB.ComboBox lstProfesion 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   360
      ItemData        =   "frmCrearPersonaje.frx":15F942
      Left            =   480
      List            =   "frmCrearPersonaje.frx":15F964
      Style           =   2  'Dropdown List
      TabIndex        =   31
      Top             =   3000
      Width           =   3705
   End
   Begin VB.ComboBox lstGenero 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   360
      ItemData        =   "frmCrearPersonaje.frx":15F9BE
      Left            =   480
      List            =   "frmCrearPersonaje.frx":15F9C8
      Style           =   2  'Dropdown List
      TabIndex        =   30
      Top             =   2205
      Width           =   3705
   End
   Begin VB.ComboBox lstRaza 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   360
      ItemData        =   "frmCrearPersonaje.frx":15F9DB
      Left            =   480
      List            =   "frmCrearPersonaje.frx":15F9FA
      Style           =   2  'Dropdown List
      TabIndex        =   29
      Top             =   1455
      Width           =   3705
   End
   Begin VB.ComboBox lstHogar 
      BackColor       =   &H00000000&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":15FA4A
      Left            =   8520
      List            =   "frmCrearPersonaje.frx":15FA5A
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   4320
      Visible         =   0   'False
      Width           =   2565
   End
   Begin VB.TextBox txtNombre 
      BackColor       =   &H80000012&
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Left            =   480
      TabIndex        =   0
      Top             =   645
      Width           =   3705
   End
   Begin VB.Label lblFuerzaTotal 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Left            =   11160
      TabIndex        =   50
      Top             =   750
      Width           =   345
   End
   Begin VB.Label lblAgilidadTotal 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   11160
      TabIndex        =   49
      Top             =   1200
      Width           =   345
   End
   Begin VB.Label lblConstitucionTotal 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   11160
      TabIndex        =   48
      Top             =   2625
      Width           =   345
   End
   Begin VB.Label lblInteligenciaTotal 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   11160
      TabIndex        =   47
      Top             =   1680
      Width           =   330
   End
   Begin VB.Label lblCarismaTotal 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   11160
      TabIndex        =   46
      Top             =   2160
      Width           =   330
   End
   Begin VB.Label lblHogar 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Minas Tirith"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   8160
      TabIndex        =   45
      Top             =   4920
      Width           =   3135
   End
   Begin VB.Label lblTotales 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "75"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   255
      Left            =   9840
      TabIndex        =   44
      Top             =   3960
      Width           =   600
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "+3"
      ForeColor       =   &H00FFFF80&
      Height          =   195
      Left            =   5610
      TabIndex        =   33
      Top             =   165
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Image1 
      Height          =   3120
      Left            =   4785
      Stretch         =   -1  'True
      Top             =   675
      Width           =   2475
   End
   Begin VB.Label Puntos 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Left            =   2655
      TabIndex        =   32
      Top             =   3615
      Width           =   390
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   3
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":15FA83
      MousePointer    =   99  'Custom
      Top             =   4575
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   5
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":15FBD5
      MousePointer    =   99  'Custom
      Top             =   5040
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   7
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":15FD27
      MousePointer    =   99  'Custom
      Top             =   5520
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   9
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":15FE79
      MousePointer    =   99  'Custom
      Top             =   5880
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   11
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":15FFCB
      MousePointer    =   99  'Custom
      Top             =   6360
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   13
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":16011D
      MousePointer    =   99  'Custom
      Top             =   6840
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   15
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":16026F
      MousePointer    =   99  'Custom
      Top             =   7215
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   17
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":1603C1
      MousePointer    =   99  'Custom
      Top             =   7680
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   19
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":160513
      MousePointer    =   99  'Custom
      Top             =   8070
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   21
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":160665
      MousePointer    =   99  'Custom
      Top             =   8520
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   23
      Left            =   6240
      MouseIcon       =   "frmCrearPersonaje.frx":1607B7
      MousePointer    =   99  'Custom
      Top             =   4185
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   25
      Left            =   6240
      MouseIcon       =   "frmCrearPersonaje.frx":160909
      MousePointer    =   99  'Custom
      Top             =   4575
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   27
      Left            =   6240
      MouseIcon       =   "frmCrearPersonaje.frx":160A5B
      MousePointer    =   99  'Custom
      Top             =   5055
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   1
      Left            =   2760
      MouseIcon       =   "frmCrearPersonaje.frx":160BAD
      MousePointer    =   99  'Custom
      Top             =   4170
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   0
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":160CFF
      MousePointer    =   99  'Custom
      Top             =   4200
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   2
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":160E51
      MousePointer    =   99  'Custom
      Top             =   4605
      Width           =   195
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   4
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":160FA3
      MousePointer    =   99  'Custom
      Top             =   5040
      Width           =   195
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   6
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":1610F5
      MousePointer    =   99  'Custom
      Top             =   5445
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   8
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":161247
      MousePointer    =   99  'Custom
      Top             =   5910
      Width           =   195
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   10
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":161399
      MousePointer    =   99  'Custom
      Top             =   6390
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   12
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":1614EB
      MousePointer    =   99  'Custom
      Top             =   6795
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   14
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":16163D
      MousePointer    =   99  'Custom
      Top             =   7230
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   16
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":16178F
      MousePointer    =   99  'Custom
      Top             =   7650
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   18
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":1618E1
      MousePointer    =   99  'Custom
      Top             =   8115
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   20
      Left            =   3720
      MouseIcon       =   "frmCrearPersonaje.frx":161A33
      MousePointer    =   99  'Custom
      Top             =   8535
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   22
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":161B85
      MousePointer    =   99  'Custom
      Top             =   4200
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   24
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":161CD7
      MousePointer    =   99  'Custom
      Top             =   4605
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   26
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":161E29
      MousePointer    =   99  'Custom
      Top             =   5115
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   28
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":161F7B
      MousePointer    =   99  'Custom
      Top             =   5505
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   29
      Left            =   6360
      MouseIcon       =   "frmCrearPersonaje.frx":1620CD
      MousePointer    =   99  'Custom
      Top             =   5520
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   30
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":16221F
      MousePointer    =   99  'Custom
      Top             =   5955
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   31
      Left            =   6240
      MouseIcon       =   "frmCrearPersonaje.frx":162371
      MousePointer    =   99  'Custom
      Top             =   5925
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   32
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":1624C3
      MousePointer    =   99  'Custom
      Top             =   6375
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   33
      Left            =   6240
      MouseIcon       =   "frmCrearPersonaje.frx":162615
      MousePointer    =   99  'Custom
      Top             =   6360
      Width           =   180
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   34
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":162767
      MousePointer    =   99  'Custom
      Top             =   6825
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   150
      Index           =   35
      Left            =   6240
      MouseIcon       =   "frmCrearPersonaje.frx":1628B9
      MousePointer    =   99  'Custom
      Top             =   6795
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   105
      Index           =   36
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":162A0B
      MousePointer    =   99  'Custom
      Top             =   7230
      Width           =   150
   End
   Begin VB.Image command1 
      Height          =   180
      Index           =   37
      Left            =   6240
      MouseIcon       =   "frmCrearPersonaje.frx":162B5D
      MousePointer    =   99  'Custom
      Top             =   7200
      Width           =   195
   End
   Begin VB.Image command1 
      Height          =   120
      Index           =   38
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":162CAF
      MousePointer    =   99  'Custom
      Top             =   7680
      Width           =   135
   End
   Begin VB.Image command1 
      Height          =   165
      Index           =   39
      Left            =   6360
      MouseIcon       =   "frmCrearPersonaje.frx":162E01
      MousePointer    =   99  'Custom
      Top             =   7665
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   40
      Left            =   7200
      MouseIcon       =   "frmCrearPersonaje.frx":162F53
      MousePointer    =   99  'Custom
      Top             =   8130
      Width           =   165
   End
   Begin VB.Image command1 
      Height          =   135
      Index           =   41
      Left            =   6360
      MouseIcon       =   "frmCrearPersonaje.frx":1630A5
      MousePointer    =   99  'Custom
      Top             =   8100
      Width           =   135
   End
   Begin VB.Image boton 
      Enabled         =   0   'False
      Height          =   645
      Index           =   2
      Left            =   4050
      MouseIcon       =   "frmCrearPersonaje.frx":1631F7
      MousePointer    =   99  'Custom
      Top             =   -60
      Width           =   660
   End
   Begin VB.Image boton 
      Height          =   270
      Index           =   1
      Left            =   8145
      MouseIcon       =   "frmCrearPersonaje.frx":163349
      MousePointer    =   99  'Custom
      Top             =   8640
      Width           =   1185
   End
   Begin VB.Image boton 
      Height          =   330
      Index           =   0
      Left            =   10305
      MouseIcon       =   "frmCrearPersonaje.frx":16349B
      MousePointer    =   99  'Custom
      Top             =   8640
      Width           =   1350
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   20
      Left            =   6600
      TabIndex        =   28
      Top             =   8055
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   19
      Left            =   6600
      TabIndex        =   27
      Top             =   7635
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   18
      Left            =   6600
      TabIndex        =   26
      Top             =   7155
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   17
      Left            =   6600
      TabIndex        =   25
      Top             =   6765
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   16
      Left            =   6600
      TabIndex        =   24
      Top             =   6315
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   15
      Left            =   6600
      TabIndex        =   23
      Top             =   5910
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   14
      Left            =   6600
      TabIndex        =   22
      Top             =   5460
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   13
      Left            =   6600
      TabIndex        =   21
      Top             =   5055
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   12
      Left            =   6600
      TabIndex        =   20
      Top             =   4560
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   11
      Left            =   6600
      TabIndex        =   19
      Top             =   4170
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   10
      Left            =   3120
      TabIndex        =   18
      Top             =   8520
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   9
      Left            =   3120
      TabIndex        =   17
      Top             =   8055
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   8
      Left            =   3120
      TabIndex        =   16
      Top             =   7605
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   7
      Left            =   3120
      TabIndex        =   15
      Top             =   7170
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   6
      Left            =   3120
      TabIndex        =   14
      Top             =   6720
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   5
      Left            =   3120
      TabIndex        =   13
      Top             =   6315
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   4
      Left            =   3120
      TabIndex        =   12
      Top             =   5850
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   3
      Left            =   3120
      TabIndex        =   11
      Top             =   5385
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   2
      Left            =   3120
      TabIndex        =   10
      Top             =   4935
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   9
      Top             =   4170
      Width           =   390
   End
   Begin VB.Label Skill 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Index           =   1
      Left            =   3120
      TabIndex        =   8
      Top             =   4560
      Width           =   390
   End
   Begin VB.Image imgHogar 
      Height          =   2850
      Left            =   8265
      Picture         =   "frmCrearPersonaje.frx":1635ED
      Top             =   5475
      Width           =   2985
   End
   Begin VB.Label lbCarisma 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   10320
      TabIndex        =   6
      Top             =   2160
      Width           =   330
   End
   Begin VB.Label lbSabiduria 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFF00&
      Height          =   255
      Left            =   5970
      TabIndex        =   5
      Top             =   135
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label lbInteligencia 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   10320
      TabIndex        =   4
      Top             =   1680
      Width           =   330
   End
   Begin VB.Label lbConstitucion 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   10320
      TabIndex        =   3
      Top             =   2625
      Width           =   345
   End
   Begin VB.Label lbAgilidad 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   315
      Left            =   10320
      TabIndex        =   2
      Top             =   1200
      Width           =   345
   End
   Begin VB.Label lbFuerza 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Left            =   10320
      TabIndex        =   1
      Top             =   750
      Width           =   345
   End
End
Attribute VB_Name = "frmCrearPersonaje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
'
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez

Option Explicit

Public SkillPoints As Byte

Function CheckData() As Boolean
If UserRaza = "" Then
    MsgBox "Seleccione la raza del personaje."
    Exit Function
End If

If UserSexo = "" Then
    MsgBox "Seleccione el sexo del personaje."
    Exit Function
End If

If UserClase = "" Then
    MsgBox "Seleccione la clase del personaje."
    Exit Function
End If

If UserClase = "" Then
    MsgBox "Seleccione la clase del personaje."
    Exit Function
End If

'If UserHogar = "" Then
    'MsgBox "Seleccione el hogar del personaje."
    'Exit Function
'End If

If SkillPoints > 0 Then
    MsgBox "Asigne los skillpoints del personaje."
    Exit Function
End If

If (Val(lbFuerza.Caption) + Val(lbAgilidad.Caption) + Val(lbCarisma.Caption) + Val(lbConstitucion.Caption) + Val(lbInteligencia.Caption)) > 75 Then
    MsgBox "Los atributos no pueden superar el total de 75 puntos."
    Exit Function
End If

If UserRaza = "Uruk" And UserSexo = "Mujer" Then
    MsgBox "No existen los uruks femeninos, selecciona el sexo masculino."
    Exit Function
End If

Dim i As Integer
For i = 1 To NUMATRIBUTOS
    If UserAtributos(i) = 0 Then
        MsgBox "Los atributos del personaje no son válidos."
        Exit Function
    End If
Next i

CheckData = True


End Function

Private Sub boton_Click(Index As Integer)
Dim NaceAleatorio As Integer
Dim MiNombre As String

Call PlayWaveDS(SND_CLICK)

Select Case Index
    Case 0
        
        Dim i As Integer
        Dim k As Object
        i = 1
        For Each k In Skill
            UserSkills(i) = k.Caption
            i = i + 1
        Next
        
        For i = 1 To 10
            If Mid(txtNombre.Text, i, 1) = " " Then
                MsgBox "Debes introducir nombres simples, sin espacios y con menos de 11 caracteres."
                Exit Sub
            Else
                MiNombre = MiNombre & Mid(txtNombre.Text, i, 1)
            End If
        Next i
        
        txtNombre.Text = MiNombre
        UserName = txtNombre.Text
        
        If Right(UserName, 1) = " " Then
                UserName = RTrim(UserName)
                MsgBox "Nombre invalido, se han removido los espacios al final del nombre"
        End If
        
        UserRaza = lstRaza.List(lstRaza.ListIndex)
        UserSexo = lstGenero.List(lstGenero.ListIndex)
        UserClase = lstProfesion.List(lstProfesion.ListIndex)
        
        UserAtributos(1) = Val(lbFuerza.Caption)
        UserAtributos(2) = Val(lbInteligencia.Caption)
        UserAtributos(3) = Val(lbAgilidad.Caption)
        UserAtributos(4) = Val(lbCarisma.Caption)
        UserAtributos(5) = Val(lbConstitucion.Caption)
        
        Select Case UCase$(UserRaza)
            Case "HOBBIT"
                UserHogar = "Hobbiton"
            Case "ELFO"
                NaceAleatorio = RandomNumber(1, 3)
                If NaceAleatorio = 1 Then
                    UserHogar = "Rivendell"
                ElseIf NaceAleatorio = 2 Then
                    UserHogar = "Lorien"
                Else
                    UserHogar = "Mirkwood"
                End If
            Case "ENANO"
                UserHogar = "Solitaria"
            Case "HUMANO"
                NaceAleatorio = RandomNumber(1, 2)
                If NaceAleatorio = 1 Then
                    UserHogar = "Edoras"
                Else
                    UserHogar = "Lago"
                End If
            Case "ORCO"
                NaceAleatorio = RandomNumber(1, 2)
                If NaceAleatorio = 1 Then
                    UserHogar = "Morgul"
                Else
                    UserHogar = "Morannon"
                End If
            Case "URUK"
                NaceAleatorio = RandomNumber(1, 2)
                If NaceAleatorio = 1 Then
                    UserHogar = "Morgul"
                Else
                    UserHogar = "Morannon"
                End If
            Case "DUNEDAIN"
                NaceAleatorio = RandomNumber(1, 2)
                If NaceAleatorio = 1 Then
                    UserHogar = "Tirith"
                Else
                    UserHogar = "Osgiliath"
                End If
            Case "MEDIO ELFO"
                NaceAleatorio = RandomNumber(1, 3)
                If NaceAleatorio = 1 Then
                    UserHogar = "Rivendell"
                ElseIf NaceAleatorio = 2 Then
                    UserHogar = "Lorien"
                Else
                    UserHogar = "Mirkwood"
                End If
            Case "ELFO OSCURO"
                NaceAleatorio = RandomNumber(1, 2)
                If NaceAleatorio = 1 Then
                    UserHogar = "Morgul"
                Else
                    UserHogar = "Morannon"
                End If
            Case Else
                UserHogar = "Tirith"
        End Select
        
        If CheckData() Then frmPasswd.Show vbModal
        
    Case 1
        If Musica = 0 Then
            CurMidi = DirMidi & MIdi_Inicio & ".mp3"
            LoopMidi = 1
            'Call CargarMIDI(CurMidi)
            'Call Play_Midi
            Call LoadMP3(CurMidi)
            Call PlayMP3
        End If
        
        frmConnect.FONDO.Picture = LoadPicture(App.Path & "\Graficos\conectar.jpg")
        Me.Visible = False
        
        
    Case 2
        'Call PlayWaveDS(SND_DICE)
        'Call TirarDados
      
End Select


End Sub


Function RandomNumber(ByVal LowerBound As Variant, ByVal UpperBound As Variant) As Single

Randomize Timer

RandomNumber = (UpperBound - LowerBound + 1) * Rnd + LowerBound
If RandomNumber > UpperBound Then RandomNumber = UpperBound

End Function


Private Sub TirarDados()
'lbFuerza.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbInteligencia.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbAgilidad.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbCarisma.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
'lbConstitucion.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
Call SendData("TIRDAD")

End Sub

Private Sub cmdAgilidadmas_Click()
    If lbAgilidad.Caption < 20 Then
        lbAgilidad.Caption = lbAgilidad.Caption + 1
        lblTotales.Caption = lblTotales.Caption + 1
        lblAgilidadTotal.Caption = lblAgilidadTotal.Caption + 1
    End If
End Sub

Private Sub cmdAgilidadmenos_Click()
    If lbAgilidad.Caption > 10 Then
        lbAgilidad.Caption = lbAgilidad.Caption - 1
        lblTotales.Caption = lblTotales.Caption - 1
        lblAgilidadTotal.Caption = lblAgilidadTotal.Caption - 1
    End If
End Sub

Private Sub cmdCarismamas_Click()
    If lbCarisma.Caption < 20 Then
        lbCarisma.Caption = lbCarisma.Caption + 1
        lblTotales.Caption = lblTotales.Caption + 1
        lblCarismaTotal.Caption = lblCarismaTotal.Caption + 1
    End If
End Sub

Private Sub cmdCarismamenos_Click()
    If lbCarisma.Caption > 10 Then
        lbCarisma.Caption = lbCarisma.Caption - 1
        lblTotales.Caption = lblTotales.Caption - 1
        lblCarismaTotal.Caption = lblCarismaTotal.Caption - 1
    End If
End Sub

Private Sub cmdConstitucionmas_Click()
    If lbConstitucion.Caption < 20 Then
        lbConstitucion.Caption = lbConstitucion.Caption + 1
        lblTotales.Caption = lblTotales.Caption + 1
        lblConstitucionTotal.Caption = lblConstitucionTotal.Caption + 1
    End If
End Sub

Private Sub cmdConstitucionmenos_Click()
    If lbConstitucion.Caption > 10 Then
        lbConstitucion.Caption = lbConstitucion.Caption - 1
        lblTotales.Caption = lblTotales.Caption - 1
        lblConstitucionTotal.Caption = lblConstitucionTotal.Caption - 1
    End If
End Sub

Private Sub cmdFuerzaMas_Click()
    If lbFuerza.Caption < 20 Then
        lbFuerza.Caption = lbFuerza.Caption + 1
        lblTotales.Caption = lblTotales.Caption + 1
        lblFuerzaTotal.Caption = lblFuerzaTotal.Caption + 1
    End If
End Sub

Private Sub cmdFuerzaMenos_Click()
    If lbFuerza.Caption > 10 Then
        lbFuerza.Caption = lbFuerza.Caption - 1
        lblTotales.Caption = lblTotales.Caption - 1
        lblFuerzaTotal.Caption = lblFuerzaTotal.Caption - 1
    End If
End Sub

Private Sub cmdInteligenciamas_Click()
    If lbInteligencia.Caption < 20 Then
        lbInteligencia.Caption = lbInteligencia.Caption + 1
        lblTotales.Caption = lblTotales.Caption + 1
        lblInteligenciaTotal.Caption = lblInteligenciaTotal.Caption + 1
    End If
End Sub

Private Sub cmdInteligenciamenos_Click()
    If lbInteligencia.Caption > 10 Then
        lbInteligencia.Caption = lbInteligencia.Caption - 1
        lblTotales.Caption = lblTotales.Caption - 1
        lblInteligenciaTotal.Caption = lblInteligenciaTotal.Caption - 1
    End If
End Sub

Private Sub Command1_Click(Index As Integer)
Call PlayWaveDS(SND_CLICK)

Dim indice
If Index Mod 2 = 0 Then
    If SkillPoints > 0 Then
        indice = Index \ 2
        Skill(indice).Caption = Val(Skill(indice).Caption) + 1
        SkillPoints = SkillPoints - 1
    End If
Else
    If SkillPoints < 10 Then
        
        indice = Index \ 2
        If Val(Skill(indice).Caption) > 0 Then
            Skill(indice).Caption = Val(Skill(indice).Caption) - 1
            SkillPoints = SkillPoints + 1
        End If
    End If
End If

Puntos.Caption = SkillPoints
End Sub

Private Sub Form_Load()
SkillPoints = 10
Puntos.Caption = SkillPoints
Me.Picture = LoadPicture(App.Path & "\graficos\CP-Interface.jpg")
imgHogar.Picture = LoadPicture(App.Path & "\graficos\CP-Ullathorpe.jpg")

Dim i As Integer
lstProfesion.Clear
For i = LBound(ListaClases) To UBound(ListaClases)
    lstProfesion.AddItem ListaClases(i)
Next i

lstProfesion.ListIndex = 0
lstGenero.ListIndex = 0
lstRaza.ListIndex = 0
lstHogar.ListIndex = 0

Image1.Picture = LoadPicture(App.Path & "\graficos\" & lstProfesion.Text & ".jpg")
Call TirarDados
End Sub


Private Sub lstProfesion_Click()
On Error Resume Next
Image1.Picture = LoadPicture(App.Path & "\graficos\" & lstProfesion.Text & ".jpg")
End Sub

Private Sub tmrAntiTOut_Timer()
If EstadoLogin = Dados Then
    Call SendData("PING")
End If
End Sub

Private Sub tmrHogar_Timer()
If lstRaza.List(lstRaza.ListIndex) = "Elfo" Then
        lblHogar.Caption = "Ciudades élficas"
        lblFuerzaTotal.Caption = lbFuerza.Caption - 1
        lblAgilidadTotal.Caption = lbAgilidad.Caption + 2
        lblInteligenciaTotal.Caption = lbInteligencia.Caption + 2
        lblCarismaTotal.Caption = lbCarisma.Caption + 2
        lblConstitucionTotal.Caption = lbConstitucion.Caption - 2
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Enano" Then
        lblHogar.Caption = "Montaña Solitaria"
        lblFuerzaTotal.Caption = lbFuerza.Caption + 3
        lblAgilidadTotal.Caption = lbAgilidad.Caption - 2
        lblInteligenciaTotal.Caption = lbInteligencia.Caption - 3
        lblCarismaTotal.Caption = lbCarisma.Caption
        lblConstitucionTotal.Caption = lbConstitucion.Caption + 2
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Hobbit" Then
        lblHogar.Caption = "Hobbiton"
        lblFuerzaTotal.Caption = lbFuerza.Caption - 2
        lblAgilidadTotal.Caption = lbAgilidad.Caption + 3
        lblInteligenciaTotal.Caption = lbInteligencia.Caption + 1
        lblCarismaTotal.Caption = lbCarisma.Caption + 1
        lblConstitucionTotal.Caption = lbConstitucion.Caption - 2
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Humano" Then
        lblHogar.Caption = "Édoras o Del Lago"
        lblFuerzaTotal.Caption = lbFuerza.Caption + 1
        lblAgilidadTotal.Caption = lbAgilidad.Caption - 1
        lblInteligenciaTotal.Caption = lbInteligencia.Caption + 1
        lblCarismaTotal.Caption = lbCarisma.Caption
        lblConstitucionTotal.Caption = lbConstitucion.Caption - 1
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Orco" Then
        lblHogar.Caption = "Morgul o Morannon"
        lblFuerzaTotal.Caption = lbFuerza.Caption + 1
        lblAgilidadTotal.Caption = lbAgilidad.Caption + 1
        lblInteligenciaTotal.Caption = lbInteligencia.Caption - 2
        lblCarismaTotal.Caption = lbCarisma.Caption - 2
        lblConstitucionTotal.Caption = lbConstitucion.Caption
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Uruk" Then
        lblHogar.Caption = "Morgul o Morannon"
        lblFuerzaTotal.Caption = lbFuerza.Caption + 2
        lblAgilidadTotal.Caption = lbAgilidad.Caption - 2
        lblInteligenciaTotal.Caption = lbInteligencia.Caption - 2
        lblCarismaTotal.Caption = lbCarisma.Caption - 1
        lblConstitucionTotal.Caption = lbConstitucion.Caption + 2
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Dunedain" Then
        lblHogar.Caption = "Gondor"
        lblFuerzaTotal.Caption = lbFuerza.Caption + 2
        lblAgilidadTotal.Caption = lbAgilidad.Caption - 1
        lblInteligenciaTotal.Caption = lbInteligencia.Caption - 1
        lblCarismaTotal.Caption = lbCarisma.Caption + 1
        lblConstitucionTotal.Caption = lbConstitucion.Caption + 1
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Medio Elfo" Then
        lblHogar.Caption = "Ciudades élficas"
        lblFuerzaTotal.Caption = lbFuerza.Caption
        lblAgilidadTotal.Caption = lbAgilidad.Caption + 1
        lblInteligenciaTotal.Caption = lbInteligencia.Caption + 2
        lblCarismaTotal.Caption = lbCarisma.Caption + 2
        lblConstitucionTotal.Caption = lbConstitucion.Caption - 1
    ElseIf lstRaza.List(lstRaza.ListIndex) = "Elfo Oscuro" Then
        lblHogar.Caption = "Morgul o Morannon"
        lblFuerzaTotal.Caption = lbFuerza.Caption + 1
        lblAgilidadTotal.Caption = lbAgilidad.Caption + 1
        lblInteligenciaTotal.Caption = lbInteligencia.Caption + 1
        lblCarismaTotal.Caption = lbCarisma.Caption
        lblConstitucionTotal.Caption = lbConstitucion.Caption - 1
    Else
        lblHogar.Caption = "Minas Tirith"
        lblFuerzaTotal.Caption = lbFuerza.Caption
        lblAgilidadTotal.Caption = lbAgilidad.Caption
        lblInteligenciaTotal.Caption = lbInteligencia.Caption
        lblCarismaTotal.Caption = lbCarisma.Caption
        lblConstitucionTotal.Caption = lbConstitucion.Caption
End If


End Sub

Private Sub txtNombre_Change()
txtNombre.Text = LTrim(txtNombre.Text)
End Sub

Private Sub txtNombre_GotFocus()
MsgBox "Sea cuidadoso al seleccionar el nombre de su personaje, Argentum es un juego de rol, un mundo magico y fantastico, si selecciona un nombre obsceno o con connotación politica los administradores borrarán su personaje y no habrá ninguna posibilidad de recuperarlo."
End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
 KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

