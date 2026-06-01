VERSION 5.00
Begin VB.Form frmMapa 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8385
   ClientLeft      =   375
   ClientTop       =   375
   ClientWidth     =   11370
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8385
   ScaleWidth      =   11370
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir del Mapa de ArgOnath"
      Height          =   255
      Left            =   8115
      TabIndex        =   138
      Top             =   7440
      Width           =   2895
   End
   Begin VB.CommandButton cmdDungeons 
      Caption         =   "Ver Dungeons de ArgOnath"
      Height          =   255
      Left            =   8115
      TabIndex        =   137
      Top             =   6960
      Width           =   2895
   End
   Begin VB.TextBox txtEnemigos 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      ForeColor       =   &H0000FFFF&
      Height          =   1815
      Left            =   8115
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   135
      Top             =   4680
      Width           =   2895
   End
   Begin VB.TextBox txtDesc 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      ForeColor       =   &H0000FFFF&
      Height          =   2295
      Left            =   8115
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   134
      Top             =   1800
      Width           =   2895
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "299"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   40
      Left            =   5880
      TabIndex        =   271
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "298"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   39
      Left            =   5520
      TabIndex        =   270
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "297"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   38
      Left            =   5160
      TabIndex        =   269
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "296"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   37
      Left            =   4800
      TabIndex        =   268
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "295"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   36
      Left            =   4440
      TabIndex        =   267
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "294"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   35
      Left            =   4080
      TabIndex        =   266
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "293"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   34
      Left            =   3720
      TabIndex        =   265
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "292"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   33
      Left            =   3360
      TabIndex        =   264
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "291"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   32
      Left            =   3000
      TabIndex        =   263
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "290"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   31
      Left            =   2640
      TabIndex        =   262
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "289"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   30
      Left            =   2280
      TabIndex        =   261
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "288"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   29
      Left            =   1920
      TabIndex        =   260
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "287"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   28
      Left            =   1560
      TabIndex        =   259
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "286"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   27
      Left            =   1230
      TabIndex        =   258
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "285"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   26
      Left            =   870
      TabIndex        =   257
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "284"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   25
      Left            =   540
      TabIndex        =   256
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "283"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   24
      Left            =   180
      TabIndex        =   255
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "282"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   23
      Left            =   5520
      TabIndex        =   254
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "281"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   22
      Left            =   5160
      TabIndex        =   253
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "280"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   21
      Left            =   4800
      TabIndex        =   252
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "279"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   20
      Left            =   4440
      TabIndex        =   251
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "278"
      ForeColor       =   &H00000000&
      Height          =   375
      Index           =   19
      Left            =   4080
      TabIndex        =   250
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "277"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   18
      Left            =   3720
      TabIndex        =   249
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "276"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   17
      Left            =   3360
      TabIndex        =   248
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "275"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   16
      Left            =   3000
      TabIndex        =   247
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "274"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   15
      Left            =   2640
      TabIndex        =   246
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "273"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   14
      Left            =   2280
      TabIndex        =   245
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "272"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   13
      Left            =   1920
      TabIndex        =   244
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "271"
      ForeColor       =   &H00000000&
      Height          =   375
      Index           =   12
      Left            =   1590
      TabIndex        =   243
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "270"
      ForeColor       =   &H00000000&
      Height          =   375
      Index           =   11
      Left            =   1230
      TabIndex        =   242
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "269"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   10
      Left            =   870
      TabIndex        =   241
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "268"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   9
      Left            =   540
      TabIndex        =   240
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "267"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   8
      Left            =   180
      TabIndex        =   239
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "266"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   7
      Left            =   4800
      TabIndex        =   238
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "265"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   6
      Left            =   4440
      TabIndex        =   237
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "264"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   5
      Left            =   4080
      TabIndex        =   236
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "263"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   4
      Left            =   3720
      TabIndex        =   235
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "262"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   3
      Left            =   3360
      TabIndex        =   234
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "261"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   2
      Left            =   3000
      TabIndex        =   233
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "260"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   1
      Left            =   2640
      TabIndex        =   232
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "259"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   12
      Left            =   4800
      TabIndex        =   231
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "258"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   11
      Left            =   4080
      TabIndex        =   230
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "257"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   10
      Left            =   3720
      TabIndex        =   229
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "256"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   9
      Left            =   3360
      TabIndex        =   228
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "255"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   8
      Left            =   3000
      TabIndex        =   227
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "254"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   7
      Left            =   2640
      TabIndex        =   226
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "253"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   6
      Left            =   3000
      TabIndex        =   225
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "252"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   5
      Left            =   2640
      TabIndex        =   224
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "251"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   4
      Left            =   3000
      TabIndex        =   223
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "250"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   3
      Left            =   2640
      TabIndex        =   222
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "249"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   2
      Left            =   3000
      TabIndex        =   221
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "248"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   1
      Left            =   2640
      TabIndex        =   220
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label247 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "247"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3000
      TabIndex        =   219
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label243 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "243"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3000
      TabIndex        =   218
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label245 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "245"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3735
      TabIndex        =   217
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label244 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "244"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   216
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label246 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "246"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   0
      Left            =   2640
      TabIndex        =   215
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label242 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "242"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2640
      TabIndex        =   214
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label209 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "209"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   0
      Left            =   2300
      TabIndex        =   213
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label213 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "201"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2300
      TabIndex        =   212
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label211 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "193"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2300
      TabIndex        =   211
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label210 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "185"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2300
      TabIndex        =   210
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label177 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "177"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2300
      TabIndex        =   209
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label235 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "235"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5890
      TabIndex        =   208
      Top             =   5285
      Width           =   375
   End
   Begin VB.Line Line21 
      BorderWidth     =   2
      X1              =   4455
      X2              =   4065
      Y1              =   3120
      Y2              =   3120
   End
   Begin VB.Label Label204 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "224"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   207
      Top             =   6765
      Width           =   375
   End
   Begin VB.Label Label203 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "225"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   206
      Top             =   6765
      Width           =   375
   End
   Begin VB.Label Label197 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "217"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   200
      Top             =   6015
      Width           =   375
   End
   Begin VB.Label Label202 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "218"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   205
      Top             =   6015
      Width           =   375
   End
   Begin VB.Label Label201 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "220"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   0
      Left            =   6255
      TabIndex        =   204
      Top             =   6390
      Width           =   375
   End
   Begin VB.Label Label200 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "221"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   203
      Top             =   6390
      Width           =   375
   End
   Begin VB.Label Label199 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "222"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   202
      Top             =   6390
      Width           =   375
   End
   Begin VB.Label Label198 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "216"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   201
      Top             =   6015
      Width           =   375
   End
   Begin VB.Label Label196 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "212"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   199
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label195 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "213"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   198
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label194 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "214"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   197
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label193 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "226"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   0
      Left            =   6960
      TabIndex        =   196
      Top             =   6765
      Width           =   375
   End
   Begin VB.Label Label192 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "227"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   7335
      TabIndex        =   195
      Top             =   6765
      Width           =   375
   End
   Begin VB.Label Label191 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "223"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   7335
      TabIndex        =   194
      Top             =   6390
      Width           =   375
   End
   Begin VB.Label Label190 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "219"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   7335
      TabIndex        =   193
      Top             =   6015
      Width           =   375
   End
   Begin VB.Label Label181 
      BackStyle       =   0  'Transparent
      Caption         =   "Nieve"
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
      Height          =   255
      Left            =   1200
      TabIndex        =   192
      Top             =   7665
      Width           =   1095
   End
   Begin VB.Label Label139 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "215"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   7335
      TabIndex        =   191
      Top             =   5640
      Width           =   375
   End
   Begin VB.Label Label107 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "211"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   7335
      TabIndex        =   190
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "210"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   7335
      TabIndex        =   189
      Top             =   4905
      Width           =   375
   End
   Begin VB.Label Label175 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "199"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1590
      TabIndex        =   175
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label180 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "200"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1935
      TabIndex        =   180
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label184 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "175"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1605
      TabIndex        =   183
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label187 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "183"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1605
      TabIndex        =   186
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label178 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "207"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1590
      TabIndex        =   178
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label173 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "191"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1590
      TabIndex        =   173
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label188 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "182"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1245
      TabIndex        =   187
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label212 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "174"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1245
      TabIndex        =   184
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label179 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "206"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1230
      TabIndex        =   179
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label176 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "198"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1230
      TabIndex        =   176
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label174 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "190"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1230
      TabIndex        =   174
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label189 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "176"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   188
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label186 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "184"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   185
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label215 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "208"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   177
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label172 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "192"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   172
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label183 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "168"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1245
      TabIndex        =   182
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label182 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "169"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1605
      TabIndex        =   181
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label166 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "196"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   540
      TabIndex        =   166
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label171 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "197"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   870
      TabIndex        =   171
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label170 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "203"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   180
      TabIndex        =   170
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label169 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "204"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   540
      TabIndex        =   169
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label168 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "205"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   870
      TabIndex        =   168
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label167 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "195"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   180
      TabIndex        =   167
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label165 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "187"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   180
      TabIndex        =   165
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label164 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "188"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   540
      TabIndex        =   164
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label163 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "189"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   870
      TabIndex        =   163
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label158 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "172"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   540
      TabIndex        =   157
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label157 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "173"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   870
      TabIndex        =   162
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label162 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "179"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   180
      TabIndex        =   161
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label161 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "180"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   540
      TabIndex        =   160
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label160 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "181"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   870
      TabIndex        =   159
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label159 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "171"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   180
      TabIndex        =   158
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label156 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "165"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   180
      TabIndex        =   156
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label155 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "166"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   540
      TabIndex        =   155
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label154 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "167"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   870
      TabIndex        =   154
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label153 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "163"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4080
      TabIndex        =   153
      Top             =   2745
      Width           =   375
   End
   Begin VB.Label Label152 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "160"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2655
      TabIndex        =   152
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label151 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "162"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1605
      TabIndex        =   151
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label150 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "161"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1605
      TabIndex        =   150
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label97 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "24"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   41
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label149 
      BackStyle       =   0  'Transparent
      Caption         =   "Tierra Negra"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2700
      TabIndex        =   149
      Top             =   7920
      Width           =   1215
   End
   Begin VB.Label Label146 
      BackStyle       =   0  'Transparent
      Caption         =   "Camino"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008080&
      Height          =   255
      Left            =   240
      TabIndex        =   148
      Top             =   7680
      Width           =   1095
   End
   Begin VB.Label Label145 
      BackStyle       =   0  'Transparent
      Caption         =   "Desierto o zona árida"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   255
      Left            =   2700
      TabIndex        =   147
      Top             =   7440
      Width           =   2535
   End
   Begin VB.Label Label144 
      BackStyle       =   0  'Transparent
      Caption         =   "Bosque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004040&
      Height          =   255
      Left            =   2700
      TabIndex        =   146
      Top             =   7680
      Width           =   1095
   End
   Begin VB.Label Label143 
      BackStyle       =   0  'Transparent
      Caption         =   "Prado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   255
      Left            =   240
      TabIndex        =   145
      Top             =   7920
      Width           =   1095
   End
   Begin VB.Label Label142 
      BackStyle       =   0  'Transparent
      Caption         =   "Zona especial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   255
      Left            =   1215
      TabIndex        =   144
      Top             =   7905
      Width           =   1695
   End
   Begin VB.Label Label141 
      BackStyle       =   0  'Transparent
      Caption         =   "Ciudad"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Left            =   240
      TabIndex        =   143
      Top             =   7440
      Width           =   1095
   End
   Begin VB.Label Label140 
      BackStyle       =   0  'Transparent
      Caption         =   "Mar o rio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   1200
      TabIndex        =   142
      Top             =   7425
      Width           =   1095
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "El mundo de Argonath"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFF00&
      Height          =   525
      Left            =   1920
      TabIndex        =   141
      Top             =   135
      Width           =   4065
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Mapa seguro:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8115
      TabIndex        =   140
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label lblSeguro 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   9315
      TabIndex        =   139
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Enemigos:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9195
      TabIndex        =   136
      Top             =   4320
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9075
      TabIndex        =   133
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label lblTipo 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   9315
      TabIndex        =   132
      Top             =   480
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de mapa:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8115
      TabIndex        =   131
      Top             =   480
      Width           =   1095
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H000040C0&
      Height          =   6495
      Left            =   7875
      Top             =   240
      Width           =   3375
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00FFFFFF&
      Height          =   6495
      Left            =   120
      Top             =   810
      Width           =   7650
   End
   Begin VB.Line Line20 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   6495
      X2              =   6495
      Y1              =   1920
      Y2              =   2280
   End
   Begin VB.Line Line19 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   6495
      X2              =   6975
      Y1              =   2280
      Y2              =   2280
   End
   Begin VB.Line Line18 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   5055
      X2              =   5415
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Line Line17 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   5055
      X2              =   5055
      Y1              =   4080
      Y2              =   4440
   End
   Begin VB.Line Line16 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   4695
      X2              =   4455
      Y1              =   4440
      Y2              =   4920
   End
   Begin VB.Line Line15 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   4695
      X2              =   5055
      Y1              =   4440
      Y2              =   4440
   End
   Begin VB.Line Line14 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   5415
      X2              =   5055
      Y1              =   4080
      Y2              =   4080
   End
   Begin VB.Line Line13 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   5055
      X2              =   6495
      Y1              =   1920
      Y2              =   1920
   End
   Begin VB.Line Line12 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   5415
      X2              =   5415
      Y1              =   3000
      Y2              =   4080
   End
   Begin VB.Line Line10 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   5055
      X2              =   5055
      Y1              =   1320
      Y2              =   3000
   End
   Begin VB.Line Line11 
      BorderWidth     =   2
      X1              =   6975
      X2              =   7335
      Y1              =   4560
      Y2              =   4560
   End
   Begin VB.Line Line9 
      BorderColor     =   &H00FF0000&
      BorderWidth     =   2
      X1              =   2535
      X2              =   2535
      Y1              =   2400
      Y2              =   3120
   End
   Begin VB.Line Line8 
      BorderWidth     =   2
      X1              =   4455
      X2              =   4455
      Y1              =   3120
      Y2              =   3480
   End
   Begin VB.Line Line7 
      BorderWidth     =   2
      X1              =   6975
      X2              =   6975
      Y1              =   3840
      Y2              =   4560
   End
   Begin VB.Line Line6 
      BorderWidth     =   2
      X1              =   5535
      X2              =   6975
      Y1              =   3840
      Y2              =   3840
   End
   Begin VB.Line Line5 
      BorderWidth     =   2
      X1              =   4815
      X2              =   4335
      Y1              =   1320
      Y2              =   1320
   End
   Begin VB.Line Line4 
      BorderWidth     =   2
      X1              =   6615
      X2              =   6615
      Y1              =   3840
      Y2              =   4560
   End
   Begin VB.Line Line3 
      BorderWidth     =   2
      X1              =   7335
      X2              =   5895
      Y1              =   3480
      Y2              =   3480
   End
   Begin VB.Line Line2 
      BorderWidth     =   2
      X1              =   4815
      X2              =   4815
      Y1              =   1320
      Y2              =   2040
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   2295
      X2              =   2295
      Y1              =   1680
      Y2              =   2040
   End
   Begin VB.Label Label214 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "68"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2295
      TabIndex        =   130
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "69"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   129
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "74"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   128
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "70"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1605
      TabIndex        =   127
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label12 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "71"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1245
      TabIndex        =   126
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "73"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1245
      TabIndex        =   125
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label14 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "72"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1245
      TabIndex        =   124
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "1"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1245
      TabIndex        =   123
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "2"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1575
      TabIndex        =   122
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label16 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "3"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   121
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label17 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "4"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   120
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label18 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "16"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1935
      TabIndex        =   119
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label19 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "5"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2295
      TabIndex        =   118
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label20 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "107"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2295
      TabIndex        =   117
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label21 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "64"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2295
      TabIndex        =   116
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label22 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "17"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2295
      TabIndex        =   115
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label23 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "67"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2295
      TabIndex        =   114
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "6"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2655
      TabIndex        =   113
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "18"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2655
      TabIndex        =   112
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label26 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "7"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   111
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label27 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "19"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   110
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label28 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "8"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3735
      TabIndex        =   109
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label29 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "20"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3735
      TabIndex        =   108
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label30 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "9"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4095
      TabIndex        =   107
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label31 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "21"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4095
      TabIndex        =   106
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label32 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "10"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   105
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label33 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "62"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   104
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label34 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "63"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   103
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label35 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "13"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4455
      TabIndex        =   102
      Top             =   960
      Width           =   375
   End
   Begin VB.Label Label36 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "14"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4815
      TabIndex        =   101
      Top             =   960
      Width           =   375
   End
   Begin VB.Label Label37 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "15"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5175
      TabIndex        =   100
      Top             =   960
      Width           =   375
   End
   Begin VB.Label Label38 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "22"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   99
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label39 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "65"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   98
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label40 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "12"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   97
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label41 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "11"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   96
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label42 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "23"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   95
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label43 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "111"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   94
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label44 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "117"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   93
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label45 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "123"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   92
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label46 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "119"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   91
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label47 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "125"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   90
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label48 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "124"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   89
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label49 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "112"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   88
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label50 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "130"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   87
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label51 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "129"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   86
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label52 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "131"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   85
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label53 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "113"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   84
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label54 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "118"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   83
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label55 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "126"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   82
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label56 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "127"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   81
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label57 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "116"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   80
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label58 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "120"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   79
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label59 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "121"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   78
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label60 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "122"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   77
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label61 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "114"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   76
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label62 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "115"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   75
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label63 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "128"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   74
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label64 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "132"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   73
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label65 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "133"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   72
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label66 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "134"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   71
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label67 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "137"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   70
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label68 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "138"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   69
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label69 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "139"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   68
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label70 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "142"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   67
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label71 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "143"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   66
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "144"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   65
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label73 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "135"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   64
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label74 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "136"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   63
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label75 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "140"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   62
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label76 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "141"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   61
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label77 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "25"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   60
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label78 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "26"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   59
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label79 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "29"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   58
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label80 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "35"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   57
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label81 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "45"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   56
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label82 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "44"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   55
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label83 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "53"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   54
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label84 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "52"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   53
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label85 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "54"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   52
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label87 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "76"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3735
      TabIndex        =   51
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label88 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "75"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   50
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label89 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "32"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4095
      TabIndex        =   49
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label90 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "31"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3735
      TabIndex        =   48
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label91 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "30"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   47
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label92 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "51"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4095
      TabIndex        =   46
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label93 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "50"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3735
      TabIndex        =   45
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label94 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "49"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   44
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label95 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "42"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4095
      TabIndex        =   43
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label96 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "40"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   42
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label98 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "33"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   40
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label86 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "77"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4095
      TabIndex        =   39
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label99 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "43"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   38
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label100 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "41"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3735
      TabIndex        =   37
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label101 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "34"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   36
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label102 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "27"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4455
      TabIndex        =   35
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label103 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "28"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   4815
      TabIndex        =   34
      Top             =   3120
      Width           =   375
   End
   Begin VB.Label Label104 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "55"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   33
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label105 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "80"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   32
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label106 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "81"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5175
      TabIndex        =   31
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label108 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "152"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   30
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label109 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "153"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   29
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label110 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "82"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   28
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label111 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "146"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   27
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label113 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "149"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   26
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label114 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "150"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   25
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label115 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "36"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   24
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label116 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "78"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5535
      TabIndex        =   23
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label117 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "37"
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   5895
      TabIndex        =   22
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label118 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "48"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   21
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label119 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "39"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   20
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label120 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "79"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   19
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label121 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "38"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   18
      Top             =   3480
      Width           =   375
   End
   Begin VB.Label Label122 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "145"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   17
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label123 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "148"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   16
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label124 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "46"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   15
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label125 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "47"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   14
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label Label126 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "83"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   13
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label127 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "84"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   12
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label128 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "85"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   11
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label Label129 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "57"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   10
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label130 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "61"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   9
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label131 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "151"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6975
      TabIndex        =   8
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label132 
      Alignment       =   2  'Center
      BackColor       =   &H00008080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "56"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   7
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label Label133 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "58"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6255
      TabIndex        =   6
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label134 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "59"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   5
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label Label135 
      Alignment       =   2  'Center
      BackColor       =   &H00008000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "60"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6615
      TabIndex        =   4
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label136 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "109"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3015
      TabIndex        =   3
      Top             =   2040
      Width           =   375
   End
   Begin VB.Label Label137 
      Alignment       =   2  'Center
      BackColor       =   &H00004000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "110"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3015
      TabIndex        =   2
      Top             =   2400
      Width           =   375
   End
   Begin VB.Label Label138 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "108"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3375
      TabIndex        =   1
      Top             =   1680
      Width           =   375
   End
   Begin VB.Label Label112 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "147"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5895
      TabIndex        =   0
      Top             =   4200
      Width           =   375
   End
End
Attribute VB_Name = "frmMapa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdDungeons_Click()
    frmMapa.Hide
    frmDungeons.Show
End Sub

Private Sub cmdSalir_Click()
    frmMapa.Hide
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = ""
    lblSeguro.Caption = ""
    txtDesc.Text = ""
    txtEnemigos.Text = ""
End Sub

Private Sub Label10_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Sirenas, barcos pirata, barcos de guerra y pirañas."
End Sub

Private Sub Label100_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Abismo de Helm"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Cuando Rohan está en apuros, sus habitantes son conducidos al Abismo de Helm. Un refugio excavado en la roca del que se dice que es imposible conquistar, al menos mientras los valientes Rohirrim lo guarden. Todo lo que necesita un viajero para descansar y aprovisionarse está aquí."
    txtEnemigos.Text = ""
End Sub

Private Sub Label101_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Fangorn"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Muchos dicen que este bosque está habitado por brujas y demonios, pero si tienes el valor de aventurarte en la espesura, descubrirás su secreto de verdad."
    txtEnemigos.Text = "Ents y trasgos."
End Sub

Private Sub Label102_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Conduce a la ciudad de Galadriel y más al sur hasta Orthanc."
    txtEnemigos.Text = "Lobos, duendes, gallos y serpientes."
End Sub

Private Sub Label103_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Lórien"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "El corazón del bosque de Lórien, la ciudad de los Altos y majestuosos elfos de Galadriel. Esta es una zona para la paz y la tranquilidad como en toda tierra de elfos, pero aquí no se mirá con muy buen ojo a las demás razas."
    txtEnemigos.Text = ""
End Sub

Private Sub Label104_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Minas Tirith"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Capital del Reino de Gondor, Ciudad Blanca, presidida por la Torre de Ecthelion, donde habita desde hace siglos la familia de Senescales. Denethor es el actual senescal y no permitirá bajo ningún concepto que la ciudad sea invadida por las tropas de Mordor. Esta es una tierra de mucho ajetreo y constantes enfrentamientos."
    txtEnemigos.Text = ""
End Sub

Private Sub Label105_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Minas Tirith"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Puerto de desembarque de Minas Tirith. Las corrientes que llegan de las tierras de Harad no han traido problemas desde hace años, pero los hombres de Gondor vigilan atentamente estos mares pues nunca se sabe que pueden deparar."
    txtEnemigos.Text = ""
End Sub

Private Sub Label106_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label107_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Sur con muy poca vegetación y agua, solo los mas osados viajan por estas tierras, pues son lugares de peligrosos piratas."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos, asesinos y tortugas."
End Sub

Private Sub Label108_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label109_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label11_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label110_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label111_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Una vía de paso para los viajeros que llegan desde Osgiliath a la capital del Reino de Gondor."
    txtEnemigos.Text = "Serpientes y gallos."
End Sub

Private Sub Label112_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Osgiliath"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Segunda ciudad importante de Gondor y frontera con el Reino de Mordor. Frente de todos los ataques del Señor Oscuro. En estos parajes la situación comienza a ser insostenible y hay que andar por mucho cuidado. Al menos la ciudad ofrece un respiro para los viajeros que se acercan a tan peligrosa región."
    txtEnemigos.Text = ""
End Sub

Private Sub Label113_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, serpientes y asesinos."
End Sub

Private Sub Label114_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Osos, duendes, lobos, tortugas y serpientes."
End Sub

Private Sub Label115_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Bandidos, arañas gigantes, osos y asesinos."
End Sub

Private Sub Label116_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Tortugas, demonios y zombies."
End Sub

Private Sub Label117_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "La Ciénaga"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un laberinto entre charcas, semidesértico y lleno de criaturas y almas atormentadas. Nada aconsejable para pasear, pero es el único lugar por el que podemos llegar a Mordor de una forma relativamente segura."
    txtEnemigos.Text = "Serpientes, zombies y esqueletos."
End Sub

Private Sub Label118_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Antro de Ella"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Una caverna oscura y con un fuerte olor a carne de orco podrida. ¿Qué secreto alberga este antro? La criatura más vieja y temible de toda la Tierra Media: Ella Laraña, un ser sabio que no deja escapar a nadie que ose entrar en sus dominios... ¿Lo conseguirás tú? Si tienes éxito entrarás en la Tierra Negra."
    txtEnemigos.Text = "Arañas gigantes, murciélagos y Ella-Laraña."
End Sub

Private Sub Label119_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mordor"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La Tierra Negra. Su dueño es el Señor Oscuro Sauron. Únicamente los siervos del mismísimo demonio llegan hasta aquí y esperan ser bien recibidos. Ni siquiera es lugar para aventureros, pues muchos llegan, pero pocos son los que vuelven."
    txtEnemigos.Text = "Trolls, trasgos, golems y arañas gigantes."
End Sub

Private Sub Label12_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label120_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mordor"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La Tierra Negra. Su dueño es el Señor Oscuro Sauron. Únicamente los siervos del mismísimo demonio llegan hasta aquí y esperan ser bien recibidos. Ni siquiera es lugar para aventureros, pues muchos llegan, pero pocos son los que vuelven."
    txtEnemigos.Text = "Trasgos."
End Sub

Private Sub Label121_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mordor"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La Tierra Negra. Su dueño es el Señor Oscuro Sauron. Únicamente los siervos del mismísimo demonio llegan hasta aquí y esperan ser bien recibidos. Ni siquiera es lugar para aventureros, pues muchos llegan, pero pocos son los que vuelven."
    txtEnemigos.Text = "Serpientes, bandidos, trasgos, asesinos, beholders, murciélagos."
End Sub

Private Sub Label122_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mordor"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "La Tierra Negra. Su dueño es el Señor Oscuro Sauron. Únicamente los siervos del mismísimo demonio llegan hasta aquí y esperan ser bien recibidos. Ni siquiera es lugar para aventureros, pues muchos llegan, pero pocos son los que vuelven."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, trolls, serpientes y Gran Dragón Gris."
End Sub

Private Sub Label123_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mordor"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "La Tierra Negra. Su dueño es el Señor Oscuro Sauron. Únicamente los siervos del mismísimo demonio llegan hasta aquí y esperan ser bien recibidos. Ni siquiera es lugar para aventureros, pues muchos llegan, pero pocos son los que vuelven."
    txtEnemigos.Text = "Trasgos y trolls."
End Sub

Private Sub Label124_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos y jabalíes."
End Sub

Private Sub Label125_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Bandidos, osos, lobos y asesinos."
End Sub

Private Sub Label126_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label127_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label128_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label129_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Minas Morgul"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "La ciudad del Rey Brujo y sus Nazgûl. Solo los criminales descansan en paz en esta tierra y normalmente lo hacen para tramar planes destructivos contra el resto de la Tierra Media. Son parajes sombríos, sin vegetación y con la tierra teñida de negro. No aconsejable a personas de buen corazón, pues de nada les puede servir atravesar ese paraje."
    txtEnemigos.Text = ""
End Sub

Private Sub Label13_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label130_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Harad"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Ciudad de mercaderes y señores de oriente. Aquí podréis encontrar todo tipo de productos exóticos y algunas especies animales típicas de la región. Algunos hablan de bestias tan grandes como una casa y las nombran como Olifantes. Esta ciudad no es famosa por la simpatía de sus gentes, pues está compuesta por mercenarios y asesinos a sueldo."
    txtEnemigos.Text = ""
End Sub

Private Sub Label131_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Osos, asesinos, bandidos, ogros y lobos."
End Sub

Private Sub Label132_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. El cruce de caminos de la región de Ithilien. Se dice que los hombres de Gondor cazan por aquí."
    txtEnemigos.Text = "Lobos, serpientes, hormigas y goblins."
End Sub

Private Sub Label133_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, asesinos, tortugas y osos."
End Sub

Private Sub Label134_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Asesinos, osos, lobos, hormigas, ogros y bandidos."
End Sub

Private Sub Label135_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos."
End Sub

Private Sub Label136_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Viejo"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Bosque Viejo de la Comarca, un terreno difícil de atravesar, plagado de plantas y en el que raramente penetra la luz del sol. Tal vez encuentres compañía agradable entre tanta oscuridad. ¡¡Busca bien viajero!!"
    txtEnemigos.Text = "Lobos y arañas gigantes."
End Sub

Private Sub Label137_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Viejo"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Bosque Viejo de la Comarca, un terreno difícil de atravesar, plagado de plantas y en el que raramente penetra la luz del sol. Tal vez encuentres compañía agradable entre tanta oscuridad. ¡¡Busca bien viajero!!"
    txtEnemigos.Text = "Demonios, arañas gigantes y zombies."
End Sub

Private Sub Label138_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Aldea Bree"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "La pequeña aldea donde conviven medianos y hombres. Continúa siendo una región tranquila desde hace años y así lo desean sus habitantes. Es famosa su Posada del Poney Pisador. ¡¡Preguntad por Cebadilla Mantecona y sus cervezas!!"
    txtEnemigos.Text = ""
End Sub

Private Sub Label139_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Sur con muy poca vegetación y agua, solo los mas osados viajan por estas tierras, pues son lugares de peligrosos piratas."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos, asesinos y tortugas."
End Sub

Private Sub Label14_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label15_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto. Colindante con los Puertos Grises."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label150_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Gallos, serpientes, lobos, jabalíes y arañas gigantes."
End Sub


Private Sub Label151_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Gallos, serpientes, lobos, jabalíes, Demonios y arañas gigantes."
End Sub

Private Sub Label152_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Túmulos"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Tumularios."
End Sub

Private Sub Label153_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Karadhras"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Las cimas de Karadhras son lugares helados por donde el paso se torna dificil. Si quieres sobrevivir pasa bien abrigado"
    txtEnemigos.Text = "Lobos polares, osos polares, golems de hielo."
End Sub

Private Sub Label154_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label155_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label156_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label157_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label158_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label159_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label16_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Escorpiones, goblins, serpientes, gallos, demonios, murciélagos y lobos."
End Sub

Private Sub Label160_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label161_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label162_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label163_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado de Númenor"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, campiña extensa, de las tierras de Númenor, donde podrás correr grandes aventuras y visitar sus torres vigias."
    txtEnemigos.Text = "Gallos, serpientes, lobos."
End Sub

Private Sub Label164_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Ciudad de Númenor"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "La primera gran ciudad de los dunedain es ahora un reino olvidado, aunque los que todavía buscan aventuras a veces se dejan caer por allí."
    txtEnemigos.Text = "Es posible que encuentres alguna piraña."
End Sub

Private Sub Label165_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label166_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado de Númenor"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, campiña extensa, de las tierras de Númenor, donde podrás correr grandes aventuras y visitar sus torres vigias."
    txtEnemigos.Text = "Gallos, serpientes, lobos."
End Sub

Private Sub Label167_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label168_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label169_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label17_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Hormigas gigantes, murciélagos, serpientes, gallos, hormigas."
End Sub

Private Sub Label170_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label171_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado de Númenor"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, campiña extensa, de las tierras de Númenor, donde podrás correr grandes aventuras y visitar sus torres vigias."
    txtEnemigos.Text = "Gallos, serpientes, lobos."
End Sub

Private Sub Label172_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label173_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label174_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label175_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label176_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub



Private Sub Label178_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label179_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label18_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Gallos, serpientes, lobos, jabalíes y arañas gigantes."
End Sub

Private Sub Label180_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Islote abandonado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un islote abandonado, fue usado para hacer de paso a la gran ciudad de Númenor."
    txtEnemigos.Text = "Demonios del averno, magos oscuros, sirenas y leviantán."
End Sub

Private Sub Label182_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Sirenas, barcos pirata, barcos de guerra y pirañas."
End Sub

Private Sub Label183_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Sirenas, barcos pirata, barcos de guerra y pirañas."
End Sub

Private Sub Label184_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub





Private Sub Label186_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Isla Balar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Un pequeño islote en medio del Gran Océano, aquí encontrarás algunos artefactos extraños y un interesante personaje que negocia con las cabezas de la gente."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label187_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label188_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label189_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label19_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Hobbiton"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "La ciudad principal de la Comarca, con sus tranquilos habitantes, su agricultura y la bondad única de los medianos. El mejor lugar de la Tierra Media para mantenerte apartado del mundo."
    txtEnemigos.Text = ""
End Sub

Private Sub Label190_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Sur con muy poca vegetación y agua, solo los mas osados viajan por estas tierras, pues son lugares de peligrosos piratas."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos, asesinos y tortugas."
End Sub

Private Sub Label191_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Sur con muy poca vegetación y agua, solo los mas osados viajan por estas tierras, pues son lugares de peligrosos piratas."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos, asesinos, Olifante Guerrero y tortugas."
End Sub

Private Sub Label192_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Sur con muy poca vegetación y agua, solo los mas osados viajan por estas tierras, pues son lugares de peligrosos piratas."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos, asesinos, Olifante Guerrero y tortugas."
End Sub


Private Sub Label194_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label195_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label196_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label197_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Tol Morwen"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Se formó tras la anegación de las tierras de Beleriand al final de la primera edad del sol."
    txtEnemigos.Text = "Medusas y Fuegos Fatuos."
End Sub

Private Sub Label198_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label199_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Puertos Grises"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El punto de partida hacia una nueva tierra llena de deseos y promesas. Desde aquí podrás salir al mar abierto y... ¿quién sabe? tal vez algún día encuentres otros mundos."
    txtEnemigos.Text = ""
End Sub

Private Sub Label20_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Feria"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "La magia de los feriantes se ha instalado en el norte de Hobbiton. Aquí podrás apostar y tal vez ganar montones de premios. Incluso una adivina podrá desvelarte lo que te depara el futuro. El lugar perfecto para pasar un rato de ocio con los compañeros de aventuras."
    txtEnemigos.Text = ""
End Sub

Private Sub Label200_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub




Private Sub Label202_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label203_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label204_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub




Private Sub Label21_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra."
    txtEnemigos.Text = "Murciélagos y gallos."
End Sub



Private Sub Label22_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Brandivíno"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El río más importante en la Comarca. Abastece todas las huertas de la región y sirve para que los medianos se refresquen durante la época estival."
    txtEnemigos.Text = "Tortugas, serpientes, lobos y murciélagos."
End Sub

Private Sub Label23_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Brandivíno"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El río más importante en la Comarca. Abastece todas las huertas de la región y sirve para que los medianos se refresquen durante la época estival."
    txtEnemigos.Text = "Arañas gigantes, murciélagos, escorpiones, hormigas, tortugas y lobos."
End Sub

Private Sub Label235_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Morada Oscura"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Aquí se encuentra la entrada al reino de algo muy oscuro, es muy peligroso siquiera pasar por estas tierras..."
    txtEnemigos.Text = "Gran Dragón Rojo"
End Sub

Private Sub Label24_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Se dice que las almas de antiguos guerreros moran por estos parajes. ¡¡Ciudado con ellas!!"
    txtEnemigos.Text = "Duendes, gallos, lobos, bandidos."
End Sub



Private Sub Label242_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, bandidos, asesinos, hormigas, ratas, ogros y osos."
End Sub

Private Sub Label243_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Arañas y arañas gigantes."
End Sub

Private Sub Label244_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, jabalíes, serpientes, aguilas y goblins."
End Sub


Private Sub Label245_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, jabalíes, serpientes, aguilas, goblins y arañas gigantes."
End Sub

Private Sub Label246_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If (Index = 0) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Trasgos, huargos y lobos."
    End If
    
    If (Index = 1) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Lobos, dragón rojo y huargos."
    End If
    
    If (Index = 2) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Lobos, jabalíes, serpientes, aguilas y goblins."
    End If
    
    If (Index = 3) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Lobos, dragón rojo y trasgos."
    End If
    
    If (Index = 4) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Se dice que por aquí esta la entrada a la terrible madriguera de los trasgos."
        txtEnemigos.Text = "Lobos, jabalíes, serpientes, aguilas, goblins, beholder y trasgos brujos."
    End If
    
    If (Index = 5) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Araña, araña gigante, trasgos brujos, lobos."
    End If
    
    If (Index = 6) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Araña, araña gigante, trasgos brujos, lobos."
    End If
    
    If (Index = 7) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Araña, araña gigante, trasgos brujos, lobos."
    End If
    
    If (Index = 8) Then
        lblTipo.Caption = "DolGuldur"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "La antigua fortaleza, una magia oscura esta creciendo, no es seguro acercarse por aquí."
        txtEnemigos.Text = "Trasgos brujos, magos, brujas y sirenas."
    End If
    
    If (Index = 9) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Araña, araña gigante, trasgos brujos, lobos."
    End If
    
    If (Index = 10) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Osos, lobos, tortugas gigantes y asesinos."
    End If
    
    If (Index = 11) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Osos, lobos, tortugas gigantes, asesinos y demonios."
    End If
    
    If (Index = 12) Then
        lblTipo.Caption = "Prado"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
        txtEnemigos.Text = "Osos, lobos, tortugas gigantes y asesinos."
    End If
    
    
    
End Sub

Private Sub Label247_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Demonio infernal, Jabalíes, lobos, serpientes, goblins y aguilas."
End Sub

Private Sub Label25_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Ogros y trasgos."
End Sub

Private Sub Label26_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Aquí encontraremos el acceso a Bree y la magnífica taberna del Poney Pisador. Más al sur una sala de torneos para los aventureros que deseen luchar."
    txtEnemigos.Text = "Gallos y lobos."
End Sub

Private Sub Label27_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Trasgos, ogros, serpientes, arañas gigantes y gallos."
End Sub

Private Sub Label28_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra."
    txtEnemigos.Text = "Duendes y lobos."
End Sub

Private Sub Label29_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano, algo oscuro se esconde en su interior, quien se adentró nunca más volvió."
    txtEnemigos.Text = "Lord trasgos, goblins, trasgos, ogros, arañas gigantes, serpientes y gallos."
End Sub



Private Sub Label30_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Karadhras"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Las cimas de Karadhras son lugares helados por donde el paso se torna dificil. Si quieres sobrevivir pasa bien abrigado"
    txtEnemigos.Text = "Lobos polares, osos polares, golems de hielo."
End Sub

Private Sub Label31_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Karadhras"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Las cimas de Karadhras son lugares helados por donde el paso se torna dificil. Si quieres sobrevivir pasa bien abrigado"
    txtEnemigos.Text = "Lobos polares, osos polares, golems de hielo."
End Sub

Private Sub Label32_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Rivendell"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Entrada a Rivendell. Hogar de los Altos Elfos del Norte. Es posible que encuentres mucha gente de paso en este mapa, pues esta es una región de mercaderes y sabios que vagan por la Tierra Media y amenudo sus pasos los conducen hasta aquí."
    txtEnemigos.Text = ""
End Sub

Private Sub Label33_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Rivendell"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Rivendell es la ciudad del Príncipe Medioelfo Elrond. Podrás ver unas construcciones de roca sólida y bien tallada. Visita la biblioteca y el Palacio de Elrond, pues son lugares de gran interés en la región. Tal vez encuentres al mago Gandalf por estos parajes, pues adora descansar en esta ciudad. Si buscas paz y tranquilidad, esta es tu ciudad."
    txtEnemigos.Text = ""
End Sub

Private Sub Label34_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Rivendell"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Rivendell es la ciudad del Príncipe Medioelfo Elrond. Podrás ver unas construcciones de roca sólida y bien tallada. Visita la biblioteca y el Palacio de Elrond, pues son lugares de gran interés en la región. Tal vez encuentres al mago Gandalf por estos parajes, pues adora descansar en esta ciudad. Si buscas paz y tranquilidad, esta es tu ciudad."
    txtEnemigos.Text = ""
End Sub

Private Sub Label35_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Norte con muy poca vegetación y agua, solo los mas osados viajan por estas tierras. Te aconsejo que no vayas solo, amigo."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes y trasgos."
End Sub

Private Sub Label36_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Norte con muy poca vegetación y agua, solo los mas osados viajan por estas tierras. Te aconsejo que no vayas solo, amigo."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos, asesinos y tortugas."
End Sub

Private Sub Label37_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Norte con muy poca vegetación y agua, solo los mas osados viajan por estas tierras. Te aconsejo que no vayas solo, amigo."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos y medusas."
End Sub

Private Sub Label38_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Comunica Rivendell con el bosque de Lothlórien."
    txtEnemigos.Text = "Serpientes, lobos, gallos y goblins."
End Sub

Private Sub Label39_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Murciélagos, esqueletos, gallos, tortugas, zombies y serpientes."
End Sub

Private Sub Label40_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Esqueletos, goblins y serpientes."
End Sub

Private Sub Label41_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Lobos, zombies y serpientes."
End Sub

Private Sub Label42_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Zombies, tortugas, hormigas, asesinos y ratas."
End Sub

Private Sub Label43_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Murciélagos, gallos, arañas, hormigas, lobos y serpientes."
End Sub

Private Sub Label44_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Jabalíes, tortugas y goblins."
End Sub

Private Sub Label45_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Arañas."
End Sub

Private Sub Label46_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Escorpiones, tortugas, murciélagos y serpientes."
End Sub

Private Sub Label47_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Arañas."
End Sub

Private Sub Label48_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Arañas."
End Sub

Private Sub Label49_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Arañas, lobos, goblins, serpientes y murciélagos."
End Sub

Private Sub Label50_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Bosque Negro"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Bosque Negro es un terreno de abundante vegetación donde podrás encontrar casi de todo, desde hermosos seres hasta las más temibles criaturas. ¡Cuidado!"
    txtEnemigos.Text = "Arañas."
End Sub

Private Sub Label51_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Goblins, lobos, serpientes, murciélagos y esqueletos."
End Sub

Private Sub Label52_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Gallos, trasgos y arañas gigantes."
End Sub

Private Sub Label53_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Zombies, esqueletos, serpientes, murciélagos, lobos y asesinos."
End Sub

Private Sub Label54_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Silvanos"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Ciudad de los Elfos Silvanos del Bosque Negro. Tras atravesar muchos peligros por el Gran Bosque, aquí encontrarás algo de calma y paz. Sus gentes te recibirán con agrado y te reconfortarán con abundantes comidas élficas y bellas canciones."
    txtEnemigos.Text = ""
End Sub

Private Sub Label55_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Junto al camino corre un pequeño río procedente del Gran Lago."
    txtEnemigos.Text = "Tortugas, demonios y arañas gigantes."
End Sub

Private Sub Label56_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Junto al camino corre un pequeño río procedente del Gran Lago."
    txtEnemigos.Text = "Hormigas gigantes, goblins, asesinos, murciélagos y lobos."
End Sub

Private Sub Label57_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Zombies, goblins, lobos, murciélagos, Demonios y serpientes."
End Sub

Private Sub Label58_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Trasgos, arañas gigantes y goblins."
End Sub

Private Sub Label59_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. Rumbo a la Montaña Solitaria, suele estar frecuentado por enanos."
    txtEnemigos.Text = "Ogros y osos."
End Sub

Private Sub Label60_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Zombies, goblins, lobos, demonios, serpientes y murciélagos."
End Sub

Private Sub Label61_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Algo se mueve en el bosque que no quiere ser descubierto...."
    txtEnemigos.Text = "Zombies, goblins, lobos, Ents y serpientes."
End Sub

Private Sub Label62_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Montaña Solitaria"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Una rica ciudad enana se encuentra excavada bajo la montaña. Los enanos te recibirán como a un rey y tratarán de enseñarte sus costumbres. Dicen que por estos parajes habita una de las bestias más peligrosas de la Tierra Media: El dragón Smaug."
    txtEnemigos.Text = ""
End Sub

Private Sub Label63_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Ciudad del Lago"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Ciudad de hombres al norte de Gondor. Emplazada entre prados y lejos de los problemas y los enemigos. El lugar perfecto para aprovisionarte y descansar un par de días antes de continuar con tu camino."
    txtEnemigos.Text = ""
End Sub

Private Sub Label64_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, gallos, serpientes, murciélagos y zombies."
End Sub

Private Sub Label65_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, goblins, asesinos, esqueletos, zombies, serpientes, Demonios Infernales y arañas gigantes."
End Sub

Private Sub Label66_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, goblins, asesinos, esqueletos, zombies, serpientes y arañas gigantes."
End Sub

Private Sub Label67_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Esqueletos, lobos, serpientes, zombies, murciélagos, ogros y arañas gigantes."
End Sub

Private Sub Label68_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Esqueletos, murciélagos, arañas gigantes, gallos, ogros y serpientes."
End Sub

Private Sub Label69_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El suelo despide maldad, no son tierras seguras."
    txtEnemigos.Text = "Esqueletos, goblins, serpientes, murciélagos, lobos, ogros y arañas gigantes."
End Sub

Private Sub Label70_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Zombies, lobos, ogros, bandidos, asesinos y arañas gigantes."
End Sub

Private Sub Label71_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Serpientes, gallos, asesinos, arañas gigantes, esqueletos, murciélagos y bandidos."
End Sub

Private Sub Label72_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Esqueletos, lobos, murciélagos, demonios, serpientes, gallos y zombies."
End Sub

Private Sub Label73_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Gallos, murciélagos, serpientes, lobos, arañas gigantes y goblins."
End Sub

Private Sub Label74_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Ogros, lobos, arañas gigantes y serpientes."
End Sub

Private Sub Label75_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Gallos, lobos, zombies, arañas gigantes, murciélagos y serpientes."
End Sub

Private Sub Label76_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Zombies, arañas gigantes, murciélagos, lobos, ogros, esqueletos y serpientes."
End Sub

Private Sub Label77_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Tortugas, arañas gigantes, hormigas gigantes y hormigas."
End Sub

Private Sub Label78_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Ogros, tortugas, dragones rojos y lobos."
End Sub

Private Sub Label79_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Hormigas gigantes, serpientes, murciélagos, asesinos y arañas gigantes."
End Sub

Private Sub Label8_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Desierto"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Árido Desierto del Sur con muy poca vegetación y agua, solo los mas osados viajan por estas tierras, pues son lugares de peligrosos piratas."
    txtEnemigos.Text = "Arañas gigantes, escorpiones, serpientes, trasgos, asesinos y tortugas."
End Sub

Private Sub Label80_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Arañas gigantes, duendes, hormigas, escorpiones, zombies, serpientes y tortugas."
End Sub

Private Sub Label81_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Tortugas, arañas gigantes, escorpiones y hormigas gigantes."
End Sub

Private Sub Label82_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Osos, arañas gigantes, zombies, tortugas, hormigas gigantes y murciélagos."
End Sub

Private Sub Label83_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Tortugas, lobos, serpientes, osos y escorpiones."
End Sub

Private Sub Label84_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Tortugas, ratas, hormigas, escorpiones y arañas gigantes."
End Sub

Private Sub Label85_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Río Anduin"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Gran Río de la Tierra Media. Ningún maestro constructor a edificado sobre él, así que para poder atravesarlo es mejor coger el camino del norte o tener un bote propio para navegar."
    txtEnemigos.Text = "Lobos, arañas gigantes, gallos, escorpiones y serpientes."
End Sub

Private Sub Label86_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "El Sagrario"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Los jinetes de Rohan solían refugiarse aquí en las edades antiguas. Actualmente habitan algunas personas en la zona, pero cada día está más olvidada. ¿Deseas recuperar la grandeza que un día supuso esta región para los Eorlingas?"
    txtEnemigos.Text = ""
End Sub

Private Sub Label87_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Trasgos, gallos y zombies."
End Sub

Private Sub Label88_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Murciélagos, zombies, esqueletos, goblins y serpientes."
End Sub

Private Sub Label89_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, serpientes, goblins, jabalíes y gallos."
End Sub

Private Sub Label9_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label90_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Lobos, goblins, serpientes, jabalíes y murciélagos."
End Sub

Private Sub Label91_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Goblins, jabalíes, serpientes y lobos."
End Sub

Private Sub Label92_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Jabalíes, duendes, serpientes y lobos."
End Sub

Private Sub Label93_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Serpientes, gallos, lobos, jabalíes, murciélagos y duendes."
End Sub

Private Sub Label94_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Duendes, jabalíes, serpientes, lobos, arañas, arañas gigantes y trasgos brujos."
End Sub

Private Sub Label95_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Camino"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El mapa de verde y fresco prado es atravesado por un camino de tierra. El pequeño sendero nos llevará hasta el Abismo de Helm desde la ciudad de Édoras."
    txtEnemigos.Text = "Huargos salvajes."
End Sub

Private Sub Label96_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar."
    txtEnemigos.Text = "Serpientes, murciélagos, demonios, lobos y gallos."
End Sub

Private Sub Label97_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblTipo.Caption = "Prado"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Prado verde, terreno llano y fácil de atravesar. En este mapa está la entrada a las Minas de Moria, deseadas por algunos y temidas por otros. ¿Qué ocultan las minas? Descubrelo si te atreves."
    txtEnemigos.Text = "Lobos, goblins, gallos y serpientes."
End Sub

Private Sub Label98_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
lblTipo.Caption = "Orthanc"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "El Señor de esta región es el mago Saruman el Blanco, un gran Ishtari bondadoso y comprensivo... o ¿tal vez no? Las nubes se ciernen sobre este lugar, quizás estén cambiando las cosas y las fuerzas de Sauron hayan llegado hasta este rincón de la Tierra Media."
    txtEnemigos.Text = "Trasgos."
End Sub

Private Sub Label99_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Édoras"
    lblSeguro.Caption = "Es seguro"
    txtDesc.Text = "Capital de La Marca y emplazamiento del Castillo Dorado de Theoden, Rey de Rohan y Señor de los Rohirrim. Se dice que los caballos de esta región son los mejores de toda la Tierra Media. Aquellos que los han visto piensan que son seres sobrenaturales, alterados por algún hechizo. Disfruta de la compañía de los hombres y la buena cerveza en esa ciudad."
    txtEnemigos.Text = ""
End Sub

Private Sub Label177_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label209_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

    If (Index = 0) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 1) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Sirena, barco fantasma, barco pirata y barco de guerra pirata."
    End If
    
    If (Index = 2) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Sirena, barco fantasma, barco pirata, leviatán y barco de guerra pirata."
    End If
    
    If (Index = 3) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Sirena, barco fantasma, barco pirata y barco de guerra pirata."
    End If
    
    If (Index = 3) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Sirena, barco fantasma, barco pirata y barco de guerra pirata."
    End If
    
    If (Index = 4) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 5) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 6) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 7) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 8) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 9) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 10) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 11) Then
        lblTipo.Caption = "Tol Eressea"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Una antigua isla que fue usada por los elfos, abandonada hace muchísimos años por estos, es usada por tropas haradrim..."
        txtEnemigos.Text = "Olifantes acorazados, Fuego Fatuo, Elementales, Sirenas y Barcos pirata."
    End If
    
    If (Index = 12) Then
        lblTipo.Caption = "Tol Eressea"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Una antigua isla que fue usada por los elfos, abandonada hace muchísimos años por estos, es usada por tropas haradrim..."
        txtEnemigos.Text = "Olifantes acorazados, Fuego Fatuo, Elementales, Sirenas y Barcos pirata."
    End If
    
    If (Index = 13) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 14) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 15) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 16) Then
        lblTipo.Caption = "Isla Mágica (Oeste)"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Islas descubieras por antiguos elfos, actualmente son usadas por siervos del mal."
        txtEnemigos.Text = "Elementales de agua, barcos fantasmas y fuegos fatuos."
    End If
    
    If (Index = 17) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 18) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 19) Then
        lblTipo.Caption = "Isla Mágica (Este)"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Islas descubieras por antiguos elfos, actualmente son usadas por siervos del mal."
        txtEnemigos.Text = "Barco pirata, leviatán, elemental de tierra y bruja oscura."
    End If
    
    If (Index = 20) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 21) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 22) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 23) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 24) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 25) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 26) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 27) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 28) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 29) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 30) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 31) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 32) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 33) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 34) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 35) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 36) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 37) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 38) Then
        lblTipo.Caption = "Tol Fuin"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Un vestigio de Beleriand, antiguamente algunos Valar usaron islas para moverse por arda."
        txtEnemigos.Text = "Medusas y Fuegos Fatuos."
    End If
    
    If (Index = 39) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    
    If (Index = 40) Then
        lblTipo.Caption = "Mar"
        lblSeguro.Caption = "No es seguro"
        txtDesc.Text = "Mapa de mar abierto."
        txtEnemigos.Text = "Ninguno."
    End If
    

End Sub

Private Sub Label210_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label211_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label212_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label213_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Ninguno."
End Sub

Private Sub Label214_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTipo.Caption = "Mar"
    lblSeguro.Caption = "No es seguro"
    txtDesc.Text = "Mapa de mar abierto."
    txtEnemigos.Text = "Sirenas, barcos pirata y barcos de guerra."
End Sub
