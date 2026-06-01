VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.ocx"
Object = "{33101C00-75C3-11CF-A8A0-444553540000}#1.0#0"; "CSWSK32.OCX"
Object = "{48E59290-9880-11CF-9754-00AA00C00908}#1.0#0"; "MSINET.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   9000
   ClientLeft      =   360
   ClientTop       =   255
   ClientWidth     =   11910
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   Picture         =   "frmMain.frx":0CCA
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   794
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   WindowState     =   2  'Maximized
   Begin SocketWrenchCtrl.Socket Socket1 
      Left            =   2625
      Top             =   705
      _Version        =   65536
      _ExtentX        =   741
      _ExtentY        =   741
      _StockProps     =   0
      AutoResolve     =   0   'False
      Backlog         =   1
      Binary          =   0   'False
      Blocking        =   0   'False
      Broadcast       =   0   'False
      BufferSize      =   2048
      HostAddress     =   ""
      HostFile        =   ""
      HostName        =   ""
      InLine          =   0   'False
      Interval        =   0
      KeepAlive       =   0   'False
      Library         =   ""
      Linger          =   0
      LocalPort       =   0
      LocalService    =   ""
      Protocol        =   0
      RemotePort      =   0
      RemoteService   =   ""
      ReuseAddress    =   0   'False
      Route           =   -1  'True
      Timeout         =   999999
      Type            =   1
      Urgent          =   0   'False
   End
   Begin VB.Timer Macro_time 
      Enabled         =   0   'False
      Left            =   4320
      Top             =   750
   End
   Begin VB.Timer EXIT_TIME 
      Enabled         =   0   'False
      Left            =   3825
      Top             =   735
   End
   Begin VB.Timer tmrHora 
      Enabled         =   0   'False
      Interval        =   250
      Left            =   8760
      Top             =   8640
   End
   Begin VB.Timer Second 
      Enabled         =   0   'False
      Interval        =   1050
      Left            =   705
      Top             =   705
   End
   Begin VB.Timer SpoofCheck 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   225
      Top             =   705
   End
   Begin VB.Timer Trabajo 
      Enabled         =   0   'False
      Left            =   2130
      Top             =   705
   End
   Begin VB.Timer FPS 
      Interval        =   1000
      Left            =   1185
      Top             =   705
   End
   Begin InetCtlsObjects.Inet Inet1 
      Left            =   3105
      Top             =   705
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      RequestTimeout  =   30
   End
   Begin VB.Timer Attack 
      Enabled         =   0   'False
      Left            =   1665
      Top             =   705
   End
   Begin VB.TextBox SendTxt 
      BackColor       =   &H00404040&
      BorderStyle     =   0  'None
      ForeColor       =   &H0080FF80&
      Height          =   240
      Left            =   105
      MultiLine       =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      ToolTipText     =   "Chat"
      Top             =   8565
      Visible         =   0   'False
      Width           =   8130
   End
   Begin RichTextLib.RichTextBox RecTxt 
      Height          =   1575
      Left            =   90
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Mensajes del servidor"
      Top             =   6930
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   2778
      _Version        =   393217
      BackColor       =   0
      BorderStyle     =   0
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      TextRTF         =   $"frmMain.frx":16060C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox PanelDer 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8430
      Left            =   8295
      Picture         =   "frmMain.frx":160688
      ScaleHeight     =   562
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   236
      TabIndex        =   2
      Top             =   525
      Width           =   3540
      Begin VB.PictureBox Picture4 
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   90
         ScaleHeight     =   210
         ScaleWidth      =   180
         TabIndex        =   29
         Top             =   8235
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.PictureBox Picture1 
         BackColor       =   &H8000000D&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3165
         ScaleHeight     =   33
         ScaleMode       =   0  'User
         ScaleWidth      =   8
         TabIndex        =   28
         Top             =   1215
         Visible         =   0   'False
         Width           =   120
      End
      Begin VB.PictureBox Picture2 
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3285
         ScaleHeight     =   33
         ScaleMode       =   0  'User
         ScaleWidth      =   8
         TabIndex        =   27
         Top             =   1215
         Visible         =   0   'False
         Width           =   120
      End
      Begin VB.PictureBox Picture3 
         BackColor       =   &H00FF0000&
         BorderStyle     =   0  'None
         FillColor       =   &H00FF80FF&
         BeginProperty Font 
            Name            =   "Georgia"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   3405
         ScaleHeight     =   33
         ScaleMode       =   0  'User
         ScaleWidth      =   7
         TabIndex        =   26
         Top             =   1215
         Visible         =   0   'False
         Width           =   105
      End
      Begin VB.PictureBox Picture10 
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   1005
         Picture         =   "frmMain.frx":1C1912
         ScaleHeight     =   44
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   78
         TabIndex        =   24
         Top             =   8340
         Visible         =   0   'False
         Width           =   1230
      End
      Begin VB.PictureBox pctDiaNoche 
         AutoSize        =   -1  'True
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   2265
         Picture         =   "frmMain.frx":1C41E4
         ScaleHeight     =   660
         ScaleWidth      =   1170
         TabIndex        =   16
         Top             =   8490
         Visible         =   0   'False
         Width           =   1230
      End
      Begin VB.CommandButton DespInv 
         Caption         =   "Bajar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   555
         MouseIcon       =   "frmMain.frx":1C6AB6
         MousePointer    =   99  'Custom
         TabIndex        =   10
         Top             =   4620
         Visible         =   0   'False
         Width           =   2400
      End
      Begin VB.CommandButton DespInv 
         Caption         =   "Subir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   0
         Left            =   555
         MouseIcon       =   "frmMain.frx":1C6C08
         MousePointer    =   99  'Custom
         TabIndex        =   9
         Top             =   1995
         Visible         =   0   'False
         Width           =   2430
      End
      Begin VB.PictureBox picInv 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         CausesValidation=   0   'False
         ClipControls    =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   2400
         Left            =   495
         ScaleHeight     =   160
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   161
         TabIndex        =   8
         Top             =   2235
         Width           =   2415
      End
      Begin VB.ListBox hlst 
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   2400
         Left            =   375
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   2085
         Visible         =   0   'False
         Width           =   2745
      End
      Begin VB.Label lblSue 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "200/200"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   330
         TabIndex        =   35
         Top             =   7290
         Width           =   1290
      End
      Begin VB.Label lblHambre 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "200/200"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   330
         TabIndex        =   34
         Top             =   6690
         Width           =   1290
      End
      Begin VB.Label lblHP 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "200/200"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   330
         TabIndex        =   33
         Top             =   6390
         Width           =   1290
      End
      Begin VB.Label lblMana 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "200/200"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   330
         TabIndex        =   32
         Top             =   6090
         Width           =   1290
      End
      Begin VB.Label lblSed 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "200/200"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   330
         TabIndex        =   31
         Top             =   6990
         Width           =   1305
      End
      Begin VB.Label lblEnergia 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "200/200"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   165
         Left            =   330
         TabIndex        =   30
         Top             =   5775
         Width           =   1290
      End
      Begin VB.Image imgMenu5 
         Height          =   285
         Left            =   1845
         MouseIcon       =   "frmMain.frx":1C6D5A
         MousePointer    =   99  'Custom
         Top             =   7035
         Width           =   1425
      End
      Begin VB.Image imgMenu7 
         Height          =   285
         Left            =   1860
         MouseIcon       =   "frmMain.frx":1C6EAC
         MousePointer    =   99  'Custom
         Top             =   7695
         Width           =   1425
      End
      Begin VB.Image imgMenu1 
         Height          =   285
         Left            =   1875
         MouseIcon       =   "frmMain.frx":1C6FFE
         MousePointer    =   99  'Custom
         Top             =   5655
         Width           =   1425
      End
      Begin VB.Image imgMenu2 
         Height          =   285
         Left            =   1860
         MouseIcon       =   "frmMain.frx":1C7150
         MousePointer    =   99  'Custom
         Top             =   6000
         Width           =   1425
      End
      Begin VB.Image imgMenu4 
         Height          =   285
         Left            =   1860
         MouseIcon       =   "frmMain.frx":1C72A2
         MousePointer    =   99  'Custom
         Top             =   6690
         Width           =   1425
      End
      Begin VB.Image imgMenu3 
         Height          =   285
         Left            =   1830
         MouseIcon       =   "frmMain.frx":1C73F4
         MousePointer    =   99  'Custom
         Top             =   6330
         Width           =   1425
      End
      Begin VB.Image imgMenu6 
         Height          =   285
         Left            =   1875
         MouseIcon       =   "frmMain.frx":1C7546
         MousePointer    =   99  'Custom
         Top             =   7380
         Width           =   1425
      End
      Begin VB.Label lblMaxPeso 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "40"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2400
         TabIndex        =   20
         Top             =   750
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Label lblMinPeso 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "20"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2895
         TabIndex        =   19
         Top             =   750
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "/"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2655
         TabIndex        =   18
         Top             =   750
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Shape DormirAsp 
         BackColor       =   &H0080FFFF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H008080FF&
         FillColor       =   &H0000FFFF&
         Height          =   120
         Left            =   315
         Top             =   7320
         Width           =   1290
      End
      Begin VB.Label lblHora 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Hora: 12:00"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   375
         TabIndex        =   17
         Top             =   7755
         Width           =   1200
      End
      Begin VB.Image cmdInfo 
         Height          =   315
         Left            =   2265
         MouseIcon       =   "frmMain.frx":1C7698
         MousePointer    =   99  'Custom
         Top             =   4725
         Visible         =   0   'False
         Width           =   825
      End
      Begin VB.Image CmdLanzar 
         Height          =   315
         Left            =   420
         MouseIcon       =   "frmMain.frx":1C77EA
         MousePointer    =   99  'Custom
         Top             =   4725
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   315
         TabIndex        =   14
         Top             =   525
         Visible         =   0   'False
         Width           =   150
      End
      Begin VB.Label exp 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Exp:"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   210
         Left            =   375
         TabIndex        =   13
         Top             =   765
         Width           =   420
      End
      Begin VB.Image Image3 
         Height          =   195
         Index           =   2
         Left            =   630
         Top             =   7935
         Width           =   360
      End
      Begin VB.Image Image3 
         Height          =   195
         Index           =   1
         Left            =   150
         Top             =   7905
         Visible         =   0   'False
         Width           =   360
      End
      Begin VB.Image Image3 
         Height          =   195
         Index           =   0
         Left            =   375
         Top             =   7485
         Width           =   240
      End
      Begin VB.Label GldLbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   180
         Left            =   765
         TabIndex        =   12
         Top             =   7515
         Width           =   90
      End
      Begin VB.Shape AGUAsp 
         BackColor       =   &H00FF0000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00800000&
         FillColor       =   &H0000FFFF&
         Height          =   120
         Left            =   315
         Top             =   7020
         Width           =   1290
      End
      Begin VB.Shape COMIDAsp 
         BackColor       =   &H0000C000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00008000&
         FillColor       =   &H0000FFFF&
         Height          =   120
         Left            =   315
         Top             =   6720
         Width           =   1290
      End
      Begin VB.Shape MANShp 
         BackColor       =   &H00C0C000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00808000&
         Height          =   120
         Left            =   315
         Top             =   6120
         Width           =   1290
      End
      Begin VB.Shape STAShp 
         BackColor       =   &H0000FFFF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H0000FF00&
         FillColor       =   &H0000FFFF&
         Height          =   120
         Left            =   345
         Top             =   5805
         Width           =   1290
      End
      Begin VB.Shape Hpshp 
         BorderColor     =   &H000000C0&
         FillColor       =   &H000000FF&
         FillStyle       =   0  'Solid
         Height          =   120
         Left            =   315
         Top             =   6420
         Width           =   1290
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   555
         TabIndex        =   11
         Top             =   300
         Width           =   2535
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1965
         MouseIcon       =   "frmMain.frx":1C793C
         MousePointer    =   99  'Custom
         TabIndex        =   7
         Top             =   1605
         Width           =   1140
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   315
         MouseIcon       =   "frmMain.frx":1C7A8E
         MousePointer    =   99  'Custom
         TabIndex        =   6
         Top             =   1620
         Width           =   1545
      End
      Begin VB.Label lbCRIATURA 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   5.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   120
         Left            =   555
         TabIndex        =   5
         Top             =   1965
         Width           =   30
      End
      Begin VB.Label LvlLbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   1170
         TabIndex        =   4
         Top             =   525
         Width           =   120
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Nivel"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   525
         TabIndex        =   3
         Top             =   525
         Width           =   495
      End
      Begin VB.Image InvEqu 
         Height          =   4005
         Left            =   150
         Picture         =   "frmMain.frx":1C7BE0
         Top             =   1530
         Width           =   3210
      End
   End
   Begin VB.Image Image2 
      Height          =   255
      Left            =   11505
      Top             =   75
      Width           =   315
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "Georgia"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   15
      Left            =   165
      TabIndex        =   25
      Top             =   8850
      Width           =   15
   End
   Begin VB.Image Image1 
      Height          =   300
      Index           =   6
      Left            =   9420
      MouseIcon       =   "frmMain.frx":1F1BCE
      MousePointer    =   99  'Custom
      Top             =   135
      Width           =   855
   End
   Begin VB.Image Image1 
      Height          =   300
      Index           =   5
      Left            =   7935
      MouseIcon       =   "frmMain.frx":1F1D20
      MousePointer    =   99  'Custom
      Top             =   135
      Width           =   1335
   End
   Begin VB.Image Image1 
      Height          =   300
      Index           =   4
      Left            =   7155
      MouseIcon       =   "frmMain.frx":1F1E72
      MousePointer    =   99  'Custom
      Top             =   105
      Width           =   615
   End
   Begin VB.Image Image1 
      Height          =   300
      Index           =   3
      Left            =   6075
      MouseIcon       =   "frmMain.frx":1F1FC4
      MousePointer    =   99  'Custom
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lblSegundos 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11040
      TabIndex        =   23
      Top             =   8760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label lblMinutos 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10200
      TabIndex        =   22
      Top             =   8760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label lblHoras 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "12"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9360
      TabIndex        =   21
      Top             =   8760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image1 
      Height          =   300
      Index           =   1
      Left            =   3000
      MouseIcon       =   "frmMain.frx":1F2116
      MousePointer    =   99  'Custom
      Top             =   150
      Width           =   720
   End
   Begin VB.Image Image1 
      Height          =   300
      Index           =   0
      Left            =   3915
      MouseIcon       =   "frmMain.frx":1F2268
      MousePointer    =   99  'Custom
      Top             =   135
      Width           =   1035
   End
   Begin VB.Image Image1 
      Height          =   300
      Index           =   2
      Left            =   5175
      MouseIcon       =   "frmMain.frx":1F23BA
      MousePointer    =   99  'Custom
      Top             =   120
      Width           =   735
   End
   Begin VB.Shape MainViewShp 
      BorderColor     =   &H00E0E0E0&
      BorderStyle     =   0  'Transparent
      BorderWidth     =   2
      Height          =   6285
      Left            =   75
      Top             =   540
      Visible         =   0   'False
      Width           =   8235
   End
   Begin VB.Menu mnuObj 
      Caption         =   "Objeto"
      Visible         =   0   'False
      Begin VB.Menu mnuTirar 
         Caption         =   "Tirar"
      End
      Begin VB.Menu mnuUsar 
         Caption         =   "Usar"
      End
      Begin VB.Menu mnuDescripcion 
         Caption         =   "Descripcion"
      End
   End
End
Attribute VB_Name = "frmMain"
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



Public ActualSecond As Long
Public LastSecond As Long
Public tX As Integer
Public tY As Integer
Public MouseX As Long
Public MouseY As Long

Dim gDSB As DirectSoundBuffer
Dim gD As DSBUFFERDESC
Dim gW As WAVEFORMATEX
Dim gFileName As String
Dim dsE As DirectSoundEnum
Dim POS(0) As DSBPOSITIONNOTIFY
Public IsPlaying As Byte
Public exit_timer_time As Long
Dim ChangeHechi As Boolean
Dim ChangeHechiNum As Integer

Dim endEvent As Long
Implements DirectXEvent
Public replaymode As Integer
Public macro_accion As String
Public macro_x As String
Public macro_red As Integer
Public macro_green As Integer
Public macro_blue As Integer
Public macro_y As String

Private Declare Sub keybd_event Lib "user32" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)

Private Sub Captura_Screen()
Dim i As Integer

Clipboard.Clear

'capturamos
keybd_event 44, 0, 0, 0
'keybd_event 44, 0, KEYEVENTF_KEYUP, 0

'mientras no se pueda cojer el contenido
Do While Clipboard.GetData = False
DoEvents
Loop

Picture4.Picture = Clipboard.GetData
'Picture4.Print "Imagen capturada en Argonath"; time; Date
'borramos el portapapeles
Clipboard.Clear

i = 1

Do While FileExist(App.Path & "\capturas\CapturaArgOnath[" & i & "].bmp", vbNormal)
    i = i + 1
Loop

SavePicture Picture4.Picture, App.Path & "\capturas\CapturaArgOnath[" & i & "].bmp"

Do While Len(Dir(App.Path & "\capturas\CapturaArgOnath[" & i & "].bmp")) = 0
    DoEvents
Loop

Call AddtoRichTextBox(frmMain.RecTxt, "¡La captura ha sido guardada!", 255, 255, 255, False, False, False)
'ya se ha guardado el archivo

End Sub

Private Sub cmdMover_Click(Index As Integer)
    'Acción con los botones
    Dim j As Long
    Dim sTmp As String
    
    j = hlst.ListCount - 1
    'Si no hay elementos en la lista, salir
    'Corregido, antes ponía If j = 0 y no era correcto
    If j < 0 Then Exit Sub
    'El elemento seleccionado
    j = hlst.ListIndex
    'Si no hay elementos seleccionados, se usará el primero
    If j < 0 Then j = 0
    
    Select Case Index
    Case 0 'Subir
        'Si es el primero, nada que hacer
        If j = 0 Then Exit Sub
        
        'Intercambiar los elementos
        sTmp = hlst.List(j)
        hlst.List(j) = hlst.List(j - 1)
        hlst.List(j - 1) = sTmp
        
        'marcar el nuevo elemento seleccionado
        hlst.ListIndex = j - 1
    Case 1 'Bajar
        'Si es el último, nada que hacer
        If j = hlst.ListCount - 1 Then Exit Sub
        
        'intercambiar los elementos
        sTmp = hlst.List(j)
        hlst.List(j) = hlst.List(j + 1)
        hlst.List(j + 1) = sTmp
        
        'marcar el nuevo elemento
        hlst.ListIndex = j + 1
    End Select
End Sub

Private Sub cmdCaptura_Click()

End Sub

Private Sub cmdInfo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    cmdInfo.MouseIcon = LoadPicture(App.Path & "\Graficos\vara.ico")
    cmdInfo.MousePointer = vbCustom
End Sub

Private Sub CmdLanzar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    CmdLanzar.MouseIcon = LoadPicture(App.Path & "\Graficos\vara.ico")
    CmdLanzar.MousePointer = vbCustom
End Sub

Private Sub DirectXEvent_DXCallback(ByVal eventid As Long)

End Sub

Private Sub CreateEvent()
     endEvent = DirectX.CreateEvent(Me)
End Sub


Private Function LoadSoundBufferFromFile(sFile As String) As Integer
    On Error GoTo err_out
        With gD
            .lFlags = DSBCAPS_CTRLVOLUME Or DSBCAPS_CTRLPAN Or DSBCAPS_CTRLFREQUENCY Or DSBCAPS_CTRLPOSITIONNOTIFY
            .lReserved = 0
        End With
        Set gDSB = DirectSound.CreateSoundBufferFromFile(DirSound & sFile, gD, gW)
        With POS(0)
            .hEventNotify = endEvent
            .lOffset = -1
        End With
        DirectX.SetEvent endEvent
        'gDSB.SetNotificationPositions 1, POS()
    Exit Function

err_out:
    MsgBox "Error creating sound buffer", vbApplicationModal
    LoadSoundBufferFromFile = 1


End Function


Public Sub Play(ByVal Nombre As String, Optional ByVal LoopSound As Boolean = False)
    If Fx = 1 Then Exit Sub
    Call LoadSoundBufferFromFile(Nombre)

    If LoopSound Then
        gDSB.Play DSBPLAY_LOOPING
    Else
        gDSB.Play DSBPLAY_DEFAULT
    End If

End Sub

Private Sub EXIT_TIME_Timer()
If exit_timer_time < "15" Then
exit_timer_time = (exit_timer_time + "1")
Call AddtoRichTextBox(frmMain.RecTxt, "Saliendo en  " & -(exit_timer_time - 15) & " segundos", 255, 0, 0, True, False, False)
Else
exit_timer_time = "0"
frmMain.EXIT_TIME.Interval = 0
Dim i As Integer
frmMain.Socket1.Disconnect
            frmMain.Visible = False
            mando_fps = 0
            logged = False
            'frmMain.user_es_gm = 0
            frmMain.Picture1.Visible = False
            frmMain.Picture2.Visible = False
            frmMain.Picture3.Visible = False
            'UserCongelado = False
            UserParalizado = False
            IScombate = False
            pausa = False
            UserMeditar = False
            UserDescansar = False
            UserNavegando = False
            'Usercabalgando = False
            frmConnect.Visible = True
            Call frmMain.StopSound
            frmMain.IsPlaying = plNone
            bRain = False
            bFogata = False
            SkillPoints = 0
            frmMain.Label1.Visible = False
            Call Dialogos.BorrarDialogos
            For i = 1 To LastChar
                CharList(i).invisible = False
            Next i
            bO = 0
           bK = 0

            
End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If endEvent Then
        DirectX.DestroyEvent endEvent
    End If
    If prgRun = True Then
        prgRun = False
        Cancel = 1
    End If
End Sub

Public Sub StopSound()
    On Local Error Resume Next
    If Not gDSB Is Nothing Then
            gDSB.Stop
            gDSB.SetCurrentPosition 0
    End If
End Sub

Private Sub FPS_Timer()

If logged And Not frmMain.Visible Then
    Unload frmConnect
    frmMain.Show
End If

End Sub

Private Sub hlst_Click()
    If hlst.Visible = True And hlst.Enabled = True Then
        hlst.SetFocus
    End If
    
    If ChangeHechi Then
        Dim NewLugar As Integer
        Dim AntLugar As String
        NewLugar = hlst.ListIndex
        AntLugar = hlst.List(NewLugar)
        SendData "CHAN" & ChangeHechiNum + 1 & "-" & NewLugar + 1
        hlst.BackColor = vbBlack
        hlst.List(NewLugar) = hlst.List(ChangeHechiNum)
        hlst.List(ChangeHechiNum) = AntLugar
        ChangeHechi = False
        ChangeHechiNum = 0
    End If
End Sub

Private Sub hlst_DblClick()
ChangeHechi = True
ChangeHechiNum = hlst.ListIndex
hlst.BackColor = vbRed
End Sub

Private Sub pctAyuda_Click()
Call PlayWaveDS(SND_CLICK)

    If Not frmAyuda.Visible Then frmAyuda.Show (1)
End Sub

Private Sub pctAyuda_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub pctClanes_Click()
    If Not frmGuildLeader.Visible Then _
        Call SendData("GLINFO")
End Sub

Private Sub pctClanes_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub pctForo_Click()
Dim res As Long
    res = ShellExecute(Me.hwnd, "Open", "http://www.ao-argonath.com/modules.php?name=Forums", "", "", 1)
End Sub

Private Sub pctForo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub pctMapa_Click()
Call PlayWaveDS(SND_CLICK)

    If Not frmMapa.Visible Then frmMapa.Show (1)
End Sub

Private Sub pctMapa_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub pctOpciones_Click()
Call PlayWaveDS(SND_CLICK)

    '[MatuX] : 01 de Abril del 2002
        Call frmOpciones.Show(vbModeless, frmMain)
    '[END]
        
End Sub

Private Sub pctOpciones_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub pctPerfil_Click()
Call PlayWaveDS(SND_CLICK)

    LlegaronAtrib = False
    LlegaronSkills = False
    LlegoFama = False
    SendData "ATRI"
    SendData "ESKI"
    SendData "FAMA"
    Do While Not LlegaronSkills Or Not LlegaronAtrib Or Not LlegoFama
        DoEvents 'esperamos a que lleguen y mantenemos la interfaz viva
    Loop
    frmEstadisticas.Iniciar_Labels
    frmEstadisticas.Show (1)
    LlegaronAtrib = False
    LlegaronSkills = False
    LlegoFama = False
End Sub

Private Sub pctPerfil_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub pctWeb_Click()
Dim res As Long
    res = ShellExecute(Me.hwnd, "Open", "http://www.ao-argonath.com", "", "", 1)
End Sub

Private Sub pctWeb_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

End Sub

Private Sub Image2_Click()
Dim resp

resp = MsgBox("¿Deseas salir de Argonath y volver a la cruda realidad?", vbYesNo, "Salir")
If resp = vbYes Then
    Call SendData("/SALIR")
End If
End Sub

Private Sub imgMenu1_Click()
    Call PlayWaveDS(SND_CLICK)
    
    SendData ("/CONQUISTAS")
End Sub

Private Sub imgMenu2_Click()
    Call PlayWaveDS(SND_CLICK)
    
    SendData ("/MEJORES")
End Sub

Private Sub imgMenu3_Click()
    Call PlayWaveDS(SND_CLICK)
    
    frmEnviar.Caption = "Mensaje de clan"
    frmEnviar.lblEnviar.Caption = "Escribe el mensaje de clan:"
    frmEnviar.Show 1
End Sub

Private Sub imgMenu4_Click()
    Call PlayWaveDS(SND_CLICK)
    
    SendData ("/ONLINECLAN")
End Sub

Private Sub imgMenu5_Click()
    Call PlayWaveDS(SND_CLICK)
    
    Call SendData("PARTY")
End Sub

Private Sub imgMenu6_Click()
    Call PlayWaveDS(SND_CLICK)
    
    Call Captura_Screen

End Sub

Private Sub imgMenu7_Click()
    Call PlayWaveDS(SND_CLICK)
    
    frmEnviar.Caption = "Duelo"
    frmEnviar.lblEnviar.Caption = "Escribe el nombre de tu rival:"
    frmEnviar.Show 1
End Sub

Private Sub Macro_time_Timer()

If Cartel Then Cartel = False
 If Not Comerciando Then
        
        
        
        Call ConvertCPtoTP(MainViewShp.Left, MainViewShp.Top, MouseX, MouseY, tX, tY)
        If macro_accion = "proyectiles" Then
        Macro_time.Interval = 0
            macro_accion = ""
            
        Exit Sub
        End If
        If macro_accion = "" Then
            Macro_time.Interval = 0
            SendData ("RUT")
            macro_accion = ""
            Exit Sub
            
        Else
            SendData "WLC" & macro_x & "," & macro_y & "," & macro_accion
            UsingSkill = 0
            macro_red = RandomNumber(0, 255)
            macro_green = RandomNumber(0, 255)
            macro_blue = RandomNumber(0, 255)
        End If
    End If

End Sub

Private Sub SpoofCheck_Timer()

Dim IPMMSB As Byte
Dim IPMSB As Byte
Dim IPLSB As Byte
Dim IPLLSB As Byte

IPLSB = 3 + 15
IPMSB = 32 + 15
IPMMSB = 200 + 15
IPLLSB = 74 + 15

If IPdelServidor <> ((IPMMSB - 15) & "." & (IPMSB - 15) & "." & (IPLSB - 15) _
& "." & (IPLLSB - 15)) Then End

End Sub

Private Sub Second_Timer()
    ActualSecond = Mid(time, 7, 2)
    ActualSecond = ActualSecond + 1
    If ActualSecond = LastSecond Then End
    LastSecond = ActualSecond
End Sub

Private Sub tmrHora_Timer()

    If lblSegundos.Caption < 59 Then
        lblSegundos.Caption = lblSegundos.Caption + 1
        HoraActual.Segundos = HoraActual.Segundos + 1
    Else
        If lblMinutos.Caption < 59 Then
            lblMinutos.Caption = lblMinutos.Caption + 1
            HoraActual.Minutos = HoraActual.Minutos + 1
            
            If HoraActual.Horas < 10 Then
                If HoraActual.Minutos < 10 Then
                    frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":0" & HoraActual.Minutos
                Else
                    frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":" & HoraActual.Minutos
                End If
            ElseIf HoraActual.Horas >= 10 Then
                If HoraActual.Minutos < 10 Then
                    frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":0" & HoraActual.Minutos
                Else
                    frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":" & HoraActual.Minutos
                End If
            End If
        Else
            If lblHoras.Caption < 23 Then
                lblHoras.Caption = lblHoras.Caption + 1
                HoraActual.Horas = HoraActual.Horas + 1
                
                If HoraActual.Horas < 10 Then
                    If HoraActual.Minutos < 10 Then
                        frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":0" & HoraActual.Minutos
                    Else
                        frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":" & HoraActual.Minutos
                    End If
                ElseIf HoraActual.Horas >= 10 Then
                    If HoraActual.Minutos < 10 Then
                        frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":0" & HoraActual.Minutos
                    Else
                        frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":" & HoraActual.Minutos
                End If
            End If
            Else
                lblHoras.Caption = 0
                HoraActual.Horas = 0
                
                If HoraActual.Horas < 10 Then
                    If HoraActual.Minutos < 10 Then
                        frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":0" & HoraActual.Minutos
                    Else
                        frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":" & HoraActual.Minutos
                    End If
                ElseIf HoraActual.Horas >= 10 Then
                    If HoraActual.Minutos < 10 Then
                        frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":0" & HoraActual.Minutos
                    Else
                        frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":" & HoraActual.Minutos
                    End If
                End If
            End If
            lblMinutos.Caption = 0
            HoraActual.Minutos = 0
            
            If HoraActual.Horas < 10 Then
                If HoraActual.Minutos < 10 Then
                    frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":0" & HoraActual.Minutos
                Else
                    frmMain.lblHora.Caption = "Hora: 0" & HoraActual.Horas & ":" & HoraActual.Minutos
                End If
            ElseIf HoraActual.Horas >= 10 Then
                If HoraActual.Minutos < 10 Then
                    frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":0" & HoraActual.Minutos
                Else
                    frmMain.lblHora.Caption = "Hora: " & HoraActual.Horas & ":" & HoraActual.Minutos
                End If
            End If
        End If
        lblSegundos.Caption = 0
        HoraActual.Segundos = 0
    End If

End Sub

'[END]'

''''''''''''''''''''''''''''''''''''''
'     TIMERS                         '
''''''''''''''''''''''''''''''''''''''

Private Sub Trabajo_Timer()
    'NoPuedeUsar = False
End Sub

Private Sub Attack_Timer()
    'UserCanAttack = 1
End Sub

''''''''''''''''''''''''''''''''''''''
'     ITEM CONTROL                   '
''''''''''''''''''''''''''''''''''''''

Private Sub TirarItem()
    If (ItemElegido > 0 And ItemElegido < MAX_INVENTORY_SLOTS + 1) Or (ItemElegido = FLAGORO) Then
        If UserInventory(ItemElegido).Amount = 1 Then
            SendData "TI" & ItemElegido & "," & 1
        Else
           If UserInventory(ItemElegido).Amount > 1 Then
            frmCantidad.Show
           End If
        End If
    End If

    bInvMod = True
End Sub

Private Sub AgarrarItem()
    SendData "AG"
    bInvMod = True
End Sub

Private Sub UsarItem()
    If (ItemElegido > 0) And (ItemElegido < MAX_INVENTORY_SLOTS + 1) Then SendData "USA" & ItemElegido
    bInvMod = True
End Sub

Private Sub EquiparItem()
    If (ItemElegido > 0) And (ItemElegido < MAX_INVENTORY_SLOTS + 1) Then _
        SendData "EQUI" & ItemElegido
    bInvMod = True
End Sub

''''''''''''''''''''''''''''''''''''''
'     HECHIZOS CONTROL               '
''''''''''''''''''''''''''''''''''''''

Private Sub cmdLanzar_Click()
    If hlst.List(hlst.ListIndex) <> "(None)" And UserCanAttack = 1 Then
        Call SendData("LH" & hlst.ListIndex + 1)
        Call SendData("UK" & Magia)
        'UserCanAttack = 0
    End If
End Sub

Private Sub CmdInfo_Click()
    Call SendData("INFS" & hlst.ListIndex + 1)
End Sub

''''''''''''''''''''''''''''''''''''''
'     OTROS                          '
''''''''''''''''''''''''''''''''''''''

Private Sub DespInv_Click(Index As Integer)
    Select Case Index
        Case 0:
            If OffsetDelInv > 0 Then
                OffsetDelInv = OffsetDelInv - XCantItems
                my = my + 1

            End If
        Case 1:
            If OffsetDelInv < MAX_INVENTORY_SLOTS Then
                OffsetDelInv = OffsetDelInv + XCantItems
                my = my - 1
            End If
    End Select
    bInvMod = True
End Sub

Private Sub Form_Click()

'Call clean_sent
'If frmMain.replaymode = 0 Then Call verify_cheats

'    If Cartel Then Cartel = False

'    If Not Comerciando Then
'        Call ConvertCPtoTP(MainViewShp.Left, MainViewShp.Top, MouseX, MouseY, tX, tY)

'        If UsingSkill = 0 Then
'            SendData "LC" & tX & "," & tY
'        Else
'            frmMain.MousePointer = vbDefault
'            If (UsingSkill = Magia Or UsingSkill = Proyectiles) And UserCanAttack = 0 Then Exit Sub
'            SendData "WLC" & tX & "," & tY & "," & UsingSkill
'            If UsingSkill = Magia Or UsingSkill = Proyectiles Then UserCanAttack = 0
'            UsingSkill = 0
'        End If
'    End If
    
'If UsingSkill <> Pesca And UsingSkill <> Mineria And UsingSkill <> FundirMetal And UsingSkill <> Talar Then
'    If Cartel Then Cartel = False

'    If Not Comerciando Then
'        Call ConvertCPtoTP(MainViewShp.Left, MainViewShp.Top, MouseX, MouseY, tX, tY)

'        If UsingSkill = 0 Then
'            SendData "LC" & tX & "," & tY
'        Else
'             If UserCanAttack = 0 Then
'                  UsingSkill = 0
'                  frmMain.MousePointer = vbDefault
'                  Exit Sub
'              End If
'            SendData "WLC" & tX & "," & tY & "," & UsingSkill
'            UsingSkill = 0
'            frmMain.MousePointer = vbDefault
'        End If
'    End If
'Else
'        If Cartel Then Cartel = False

'    If Not Comerciando Then
'        Call ConvertCPtoTP(MainViewShp.Left, MainViewShp.Top, MouseX, MouseY, tX, tY)

'        If UsingSkill = 0 Then
'            SendData "LC" & tX & "," & tY
'        Else
'            SendData "WLC" & tX & "," & tY & "," & UsingSkill
'
'            Macro_time.Interval = 300
'            macro_x = tX
'            macro_y = tY
'            macro_accion = UsingSkill
'            UsingSkill = 0
'            frmMain.MousePointer = vbDefault
'        End If
'    End If
'    End If

    If Cartel Then Cartel = False

    If Not Comerciando Then
        Call ConvertCPtoTP(MainViewShp.Left, MainViewShp.Top, MouseX, MouseY, tX, tY)

        If UsingSkill = 0 Then
            SendData "LC" & tX & "," & tY
        Else
            frmMain.MousePointer = vbDefault
            If (UsingSkill = Magia Or UsingSkill = Proyectiles) And UserCanAttack = 0 Then Exit Sub
            SendData "WLC" & tX & "," & tY & "," & UsingSkill
            If UsingSkill = Magia Or UsingSkill = Proyectiles Then UserCanAttack = 0
            UsingSkill = 0
        End If
    End If
    
End Sub

Private Sub Form_DblClick()
    If Not frmForo.Visible Then
        SendData "RC" & tX & "," & tY
    End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next

If Macro_time.Interval > 0 And KeyCode <> vbKeyU Then
   macro_x = 0
     macro_y = 0
     macro_accion = ""
     Macro_time.Interval = 0
     Call SendData("RUT")
End If
    
If (Not SendTxt.Visible) And _
   ((KeyCode >= 65 And KeyCode <= 90) Or _
   (KeyCode >= 48 And KeyCode <= 57)) Then
        
            Select Case KeyCode
                Case vbKeyM:
                    If Musica = 1 Then
                        Musica = 0
                        Call PlayMP3
                        'Play_Midi
                    Else
                        Musica = 1
                        Call StopMP3
                        'Stop_Midi
                    End If
                Case vbKeyA:
                    Call AgarrarItem
                Case vbKeyC:
                    Call SendData("TAB")
                    IScombate = Not IScombate
                Case vbKeyE:
                    Call EquiparItem
                Case vbKeyN:
                    Nombres = Not Nombres
                Case vbKeyD
                    Call SendData("UK" & Domar)
                Case vbKeyR:
                    Call SendData("UK" & Robar)
                Case vbKeyZ:
                    Call SendData("ACTUALIZAR")
                Case vbKeyO:
                    Call SendData("UK" & Ocultarse)
                Case vbKeyT:
                    Call TirarItem
                Case vbKeyU:
                    If Macro_time.Interval > 0 Then Exit Sub
                    If Not NoPuedeUsar Then
                        NoPuedeUsar = True
                        Call UsarItem
                    End If
                
            End Select
        End If
        
        Select Case KeyCode
            Case vbKeyF1:
                Call SendData("/MEDITAR")
            Case vbKeyF2:
                Call SendData("/SILBAR")
            Case vbKeyF3:
                Call SendData("/COMERCIAR")
            Case vbKeyF4:
                Call SendData("/BOVEDA")
            Case vbKeyF5:
                Call SendData("/BALANCE")
            Case vbKeyF6:
                Call SendData("/ENTRENAR")
            Case vbKeyF7:
                Call SendData("/EST")
            Case vbKeyF8:
                Call SendData("/ONLINE")
            Case vbKeyF9:
                Call SendData("/MUERTES")
            Case vbKeyF10:
                Call SendData("SEG")
                ISseguro = Not ISseguro
            Case vbKeyF11:
                Call SendData("/RESUCITAR")
                Call SendData("/CURAR")
                
            Case vbKeyReturn:
                If Not frmCantidad.Visible Then
                    SendTxt.Visible = True
                    SendTxt.SetFocus
                End If
            Case vbKeyF12:
                FPSFLAG = Not FPSFLAG
                If Not FPSFLAG Then _
                    frmMain.Caption = "Argentum Online" & " v " & App.Major & "." & App.Minor & "." & App.Revision
            Case vbKeyControl:
                If (UserCanAttack = 1) And _
                   (Not UserDescansar) And _
                   (Not UserDormir) And _
                   (Not UserMeditar) Then
                        SendData "AT"
                        UserCanAttack = 0
                End If
        End Select
End Sub

Private Sub Form_Load()

Dim hMenu As Long
Dim menuItemCount As Long

'Obtenemos un handle al menú de sistema del formulario
hMenu = GetSystemMenu(Me.hwnd, 0)
If hMenu Then
    'Obtenemos el número de elementos del menú
    menuItemCount = GetMenuItemCount(hMenu)
    'Eliminamos el elemento Cerrar, que es el último
    'Los elemento empiezan a numerarse en cero por lo que el
    'último es menuItemCount - 1
     Call RemoveMenu(hMenu, menuItemCount - 1, _
                      MF_REMOVE Or MF_BYPOSITION)
    'Eliminamos la barra de separación que hay justo antes de la opción Cerrar
    Call RemoveMenu(hMenu, menuItemCount - 2, _
                      MF_REMOVE Or MF_BYPOSITION)
    'Forzamos el redibujado del menú. Esto refresca la barra de título
    'y deja la X deshabilitada
    Call DrawMenuBar(Me.hwnd)
End If

    'frmMain.Caption = "Argentum Online" & " V " & App.Major & "." & _
    App.Minor & "." & App.Revision
    frmMain.BorderStyle = 0
    frmMain.WindowState = 2
    PanelDer.Picture = LoadPicture(App.Path & _
    "\Graficos\Principalnuevo_sin_energia.jpg")
    
    InvEqu.Picture = LoadPicture(App.Path & _
    "\Graficos\Centronuevoinventario.jpg")
    
    frmMain.cmdInfo.Visible = False
    frmMain.CmdLanzar.Visible = False
    
    If bNoch = False Then
        frmMain.pctDiaNoche.Picture = LoadPicture(App.Path & "\Graficos\dia.jpg")
        frmMain.pctDiaNoche.Visible = True
    Else
        frmMain.pctDiaNoche.Picture = LoadPicture(App.Path & "\Graficos\noche.jpg")
        frmMain.pctDiaNoche.Visible = True
    End If
   
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MouseX = X
    MouseY = Y
End Sub

Private Sub hlst_KeyDown(KeyCode As Integer, Shift As Integer)
       KeyCode = 0
End Sub
Private Sub hlst_KeyPress(KeyAscii As Integer)
       KeyAscii = 0
End Sub
Private Sub hlst_KeyUp(KeyCode As Integer, Shift As Integer)
        KeyCode = 0
End Sub

Private Sub Image1_Click(Index As Integer)
Dim res As Long
    Call PlayWaveDS(SND_CLICK)

    Select Case Index
        Case 0
            '[MatuX] : 01 de Abril del 2002
                Call frmOpciones.Show(vbModeless, frmMain)
            '[END]
        Case 1
            LlegaronAtrib = False
            LlegaronSkills = False
            LlegoFama = False
            SendData "ATRI"
            SendData "ESKI"
            SendData "FAMA"
            Do While Not LlegaronSkills Or Not LlegaronAtrib Or Not LlegoFama
                DoEvents 'esperamos a que lleguen y mantenemos la interfaz viva
            Loop
            frmEstadisticas.Iniciar_Labels
            frmEstadisticas.Show (1)
            LlegaronAtrib = False
            LlegaronSkills = False
            LlegoFama = False
        Case 2
            If Not frmMapa.Visible Then _
                frmMapa.Show (1)
        Case 3
            If Not frmGuildLeader.Visible Then _
            Call SendData("GLINFO")
        Case 4
            res = ShellExecute(Me.hwnd, "Open", "https://argonath.foroactivo.com/", "", "", 1)
        Case 5
            res = ShellExecute(Me.hwnd, "Open", "https://argonath.foroactivo.com/", "", "", 1)
        Case 6
            If Not frmAyuda.Visible Then frmAyuda.Show (1)
    End Select
End Sub

Private Sub Image3_Click(Index As Integer)
    Select Case Index
        Case 0
            ItemElegido = FLAGORO
            If UserGLD > 0 Then
                frmCantidad.Show
            End If
    End Select
End Sub

Private Sub Label1_Click()
    Dim i As Integer
    For i = 1 To NUMSKILLS
        frmSkills3.Text1(i).Caption = UserSkills(i)
    Next i
    Alocados = SkillPoints
    frmSkills3.Puntos.Caption = "Puntos:" & SkillPoints
    frmSkills3.Show
End Sub

Private Sub Label4_Click()
    Call PlayWaveDS(SND_CLICK)

    InvEqu.Picture = LoadPicture(App.Path & "\Graficos\Centronuevoinventario.jpg")

    'DespInv(0).Visible = True
    'DespInv(1).Visible = True
    picInv.Visible = True

    hlst.Visible = False
    cmdInfo.Visible = False
    CmdLanzar.Visible = False
End Sub

Private Sub Label7_Click()
    Call PlayWaveDS(SND_CLICK)

    InvEqu.Picture = LoadPicture(App.Path & "\Graficos\Centronuevohechizos.jpg")
    '%%%%%%OCULTAMOS EL INV&&&&&&&&&&&&
    DespInv(0).Visible = False
    DespInv(1).Visible = False
    picInv.Visible = False
    hlst.Visible = True
    cmdInfo.Visible = True
    CmdLanzar.Visible = True
End Sub

Private Sub picInv_DblClick()
    If frmCarp.Visible Or frmHerrero.Visible Then Exit Sub
    
    If ItemElegido <> 0 Then SendData "USA" & ItemElegido
End Sub

Private Sub picInv_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim mx As Integer
    Dim my As Integer
    Dim aux As Integer
    mx = X \ 32 + 1
    my = Y \ 32 + 1
    aux = (mx + (my - 1) * 5) + OffsetDelInv
    If aux > 0 And aux < MAX_INVENTORY_SLOTS Then _
        picInv.ToolTipText = UserInventory(aux).Name
End Sub

Private Sub picInv_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_CLICK)

    If (Button = vbRightButton) And (ClicEnItemElegido(CInt(X), CInt(Y))) Then
        PopupMenu mnuObj
    End If

    Call ItemClick(CInt(X), CInt(Y))
End Sub

Private Sub RecTxt_Change()
    On Error Resume Next  'el .SetFocus causaba errores al salir y volver a entrar
    If SendTxt.Visible Then
        SendTxt.SetFocus
    Else
      If (Not frmComerciar.Visible) And _
         (Not frmSkills3.Visible) And _
         (Not frmMSG.Visible) And _
         (Not frmForo.Visible) And _
         (Not frmEstadisticas.Visible) And _
         (Not frmCantidad.Visible) And _
         (picInv.Visible) Then
            picInv.SetFocus
      End If
    End If
    On Error GoTo 0
End Sub

Private Sub RecTxt_KeyDown(KeyCode As Integer, Shift As Integer)
    If picInv.Visible Then
        picInv.SetFocus
    Else
        hlst.SetFocus
    End If
End Sub

Private Sub SendTxt_Change()
    stxtbuffer = SendTxt.Text
End Sub

Private Sub SendTxt_KeyPress(KeyAscii As Integer)
    If Not (KeyAscii = vbKeyBack) And _
       Not (KeyAscii >= vbKeySpace And KeyAscii <= 250) Then _
        KeyAscii = 0
End Sub

Private Sub SendTxt_KeyUp(KeyCode As Integer, Shift As Integer)
    'Send text
    If KeyCode = vbKeyReturn Then
        If Left$(stxtbuffer, 1) = "/" Then
            If UCase(Left$(stxtbuffer, 8)) = "/PASSWD " Then
                    Dim j$
                    j$ = MD5String(Right$(stxtbuffer, Len(stxtbuffer) - 8))
                    stxtbuffer = "/PASSWD " & j$
            End If
            Call SendData(stxtbuffer)
    
       'Shout
        ElseIf Left$(stxtbuffer, 1) = "-" Then
            Call SendData("-" & Right$(stxtbuffer, Len(stxtbuffer) - 1))

        'Whisper
        ElseIf Left$(stxtbuffer, 1) = "\" Then
            Call SendData("\" & Right$(stxtbuffer, Len(stxtbuffer) - 1))
    
        ElseIf Left$(stxtbuffer, 1) = "!" Then
            Call SendData(Right$(stxtbuffer, Len(stxtbuffer) - 1))
            
        'Say
        ElseIf stxtbuffer <> "" Then
            Call SendData(";" & stxtbuffer)

        End If

        stxtbuffer = ""
        SendTxt.Text = ""
        KeyCode = 0
        SendTxt.Visible = False
    End If
End Sub

''''''''''''''''''''''''''''''''''''''
'     SOCKET1                        '
''''''''''''''''''''''''''''''''''''''

Private Sub Socket1_Connect()
    
    Second.Enabled = True
    
    'If frmCrearPersonaje.Visible Then
    If EstadoLogin = CrearNuevoPj Then
        Call SendData("AOArgonath")
    'ElseIf Not frmRecuperar.Visible Then
    ElseIf EstadoLogin = Normal Then
        Call SendData("AOArgonath")
    ElseIf EstadoLogin = Dados Then
        Call SendData("AOArgonath")
    'Else
    ElseIf EstadoLogin = RecuperarPass Then
        Dim cmd$
        cmd$ = "PASSRECO" & frmRecuperar.txtNombre.Text & "~" & frmRecuperar.txtCorreo
        frmMain.Socket1.Write cmd$, Len(cmd$)
    End If
End Sub

Private Sub Socket1_Disconnect()
    LastSecond = 0
    Second.Enabled = False
    logged = False
    Connected = False
    
    Socket1.Cleanup
    
    frmConnect.MousePointer = vbNormal
    
    If frmPasswd.Visible = True Then frmPasswd.Visible = False
    frmCrearPersonaje.Visible = False
            Macro_time = 0
            macro_accion = ""
            macro_x = 0
            macro_y = 0
    frmConnect.Visible = True
    
    frmMain.Visible = False

    pausa = False
    UserMeditar = False

    UserClase = ""
    UserSexo = ""
    UserRaza = ""
    UserEmail = ""
    bO = 100
    
    Dim i As Integer
    For i = 1 To NUMSKILLS
        UserSkills(i) = 0
    Next i

    For i = 1 To NUMATRIBUTOS
        UserAtributos(i) = 0
    Next i

    SkillPoints = 0
    Alocados = 0

    Dialogos.UltimoDialogo = 0
    Dialogos.CantidadDialogos = 0
End Sub

Private Sub Socket1_LastError(ErrorCode As Integer, ErrorString As String, Response As Integer)
    If replaymode > 0 Then Exit Sub
    '*********************************************
    'Handle socket errors
    '*********************************************
    If ErrorCode = 24036 Then
        Call MsgBox("Por favor espere, intentando completar conexion.", vbApplicationModal + vbInformation + vbOKOnly + vbDefaultButton1, "Error")
        Exit Sub
    End If
    
    Call MsgBox(ErrorString, vbApplicationModal + vbInformation + vbOKOnly + vbDefaultButton1, "Error")
    frmConnect.MousePointer = 1
    Response = 0
    LastSecond = 0
    Second.Enabled = False

    frmMain.Socket1.Disconnect
    
    If frmOldPersonaje.Visible Then
        frmOldPersonaje.Visible = False
    End If

    If Not frmCrearPersonaje.Visible Then
        If Not frmBorrar.Visible And Not frmRecuperar.Visible Then
            frmConnect.Show
        End If
    Else
        frmCrearPersonaje.MousePointer = 0
    End If
End Sub

Private Sub Socket1_Read(DataLength As Integer, IsUrgent As Integer)
    Dim loopc As Integer

    Dim RD As String
    Dim rBuffer(1 To 500) As String
    Static TempString As String

    Dim CR As Integer
    Dim tChar As String
    Dim sChar As Integer
    Dim Echar As Integer
    Dim aux$
    Dim nfile As Integer

    Socket1.Read RD, DataLength

    'Check for previous broken data and add to current data
    If TempString <> "" Then
        RD = TempString & RD
        TempString = ""
    End If

    'Check for more than one line
    sChar = 1
    For loopc = 1 To Len(RD)

        tChar = Mid$(RD, loopc, 1)

        If tChar = ENDC Then
            CR = CR + 1
            Echar = loopc - sChar
            rBuffer(CR) = Mid$(RD, sChar, Echar)
            sChar = loopc + 1
        End If

    Next loopc

    'Check for broken line and save for next time
    If Len(RD) - (sChar - 1) <> 0 Then
        TempString = Mid$(RD, sChar, Len(RD))
    End If

    'Send buffer to Handle data
    For loopc = 1 To CR
        Call HandleData(rBuffer(loopc))
    Next loopc
End Sub



