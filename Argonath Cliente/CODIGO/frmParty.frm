VERSION 5.00
Begin VB.Form frmParty 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Party"
   ClientHeight    =   5475
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3570
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmParty.frx":0000
   ScaleHeight     =   365
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   238
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   10
      Left            =   2820
      TabIndex        =   35
      Top             =   4605
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   9
      Left            =   2820
      TabIndex        =   34
      Top             =   4125
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   8
      Left            =   2820
      TabIndex        =   33
      Top             =   3645
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   7
      Left            =   2820
      TabIndex        =   32
      Top             =   3165
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   6
      Left            =   2820
      TabIndex        =   31
      Top             =   2685
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   5
      Left            =   2820
      TabIndex        =   30
      Top             =   2205
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   4
      Left            =   2820
      TabIndex        =   29
      Top             =   1725
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   3
      Left            =   2820
      TabIndex        =   28
      Top             =   1245
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   2
      Left            =   2820
      TabIndex        =   27
      Top             =   765
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   1
      Left            =   2820
      TabIndex        =   26
      Top             =   285
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton Cerrar 
      Caption         =   "X"
      Height          =   255
      Index           =   0
      Left            =   3675
      TabIndex        =   25
      Top             =   4470
      Width           =   375
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Salir de la Party"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   5040
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Left            =   2040
      TabIndex        =   0
      Top             =   5040
      Width           =   1335
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   10
      Left            =   345
      TabIndex        =   24
      Top             =   4440
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   10
      Left            =   345
      Top             =   4680
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   10
      Left            =   2145
      TabIndex        =   23
      Top             =   4635
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   9
      Left            =   2145
      TabIndex        =   21
      Top             =   4155
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   9
      Left            =   345
      Top             =   4200
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   9
      Left            =   345
      Top             =   4200
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   9
      Left            =   345
      TabIndex        =   20
      Top             =   3960
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   8
      Left            =   2145
      TabIndex        =   19
      Top             =   3675
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   8
      Left            =   345
      Top             =   3720
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   8
      Left            =   345
      Top             =   3720
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   8
      Left            =   345
      TabIndex        =   18
      Top             =   3480
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   7
      Left            =   2145
      TabIndex        =   17
      Top             =   3195
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   7
      Left            =   345
      Top             =   3240
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   7
      Left            =   345
      Top             =   3240
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   7
      Left            =   345
      TabIndex        =   16
      Top             =   3000
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   6
      Left            =   2145
      TabIndex        =   15
      Top             =   2715
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   6
      Left            =   345
      Top             =   2760
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   6
      Left            =   345
      Top             =   2760
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   6
      Left            =   345
      TabIndex        =   14
      Top             =   2520
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   5
      Left            =   2145
      TabIndex        =   13
      Top             =   2235
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   5
      Left            =   345
      Top             =   2280
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   5
      Left            =   345
      Top             =   2280
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   5
      Left            =   345
      TabIndex        =   12
      Top             =   2040
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   4
      Left            =   2145
      TabIndex        =   11
      Top             =   1755
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   4
      Left            =   345
      Top             =   1800
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   4
      Left            =   345
      Top             =   1800
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   4
      Left            =   345
      TabIndex        =   10
      Top             =   1560
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   3
      Left            =   2145
      TabIndex        =   9
      Top             =   1275
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   3
      Left            =   345
      Top             =   1320
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   3
      Left            =   345
      Top             =   1320
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   3
      Left            =   345
      TabIndex        =   8
      Top             =   1080
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   2
      Left            =   2145
      TabIndex        =   7
      Top             =   795
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   2
      Left            =   345
      Top             =   840
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   2
      Left            =   345
      Top             =   840
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   2
      Left            =   345
      TabIndex        =   6
      Top             =   600
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   1
      Left            =   2145
      TabIndex        =   5
      Top             =   315
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   1
      Left            =   360
      Top             =   360
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   1
      Left            =   345
      Top             =   360
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   1
      Left            =   345
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "1/1"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   4200
      TabIndex        =   3
      Top             =   5115
      Visible         =   0   'False
      Width           =   285
   End
   Begin VB.Shape Vida 
      BackColor       =   &H000000FF&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   0
      Left            =   2400
      Top             =   5280
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   0
      Left            =   2400
      Top             =   5160
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Nick 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Juan"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Index           =   0
      Left            =   2400
      TabIndex        =   2
      Top             =   4920
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   135
      Index           =   10
      Left            =   345
      Top             =   4680
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label MSG 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   $"frmParty.frx":402D2
      ForeColor       =   &H00FFFFFF&
      Height          =   4650
      Left            =   315
      TabIndex        =   22
      Top             =   285
      Width           =   2880
   End
End
Attribute VB_Name = "frmParty"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Num As Integer
Sub Mostrar(N As String, Min As Integer, Max As Integer, Optional LId As Byte = 0)
Num = Num + 1
msg.Visible = False
Command2.Visible = True
Dim ala As Long
Nick(Num).Caption = N
ala = (Min * 11.3) / Max
ala = ala * 10
Vida(Num).Width = ala
Label1(Num).Caption = Min & "/" & Max
Nick(Num).Visible = True
Label1(Num).Visible = True
Vida(Num).Visible = True
Shape1(Num).Visible = True
If LId = 1 Then Cerrar(Num).Visible = True
End Sub

Private Sub Cerrar_Click(Index As Integer)
On Error Resume Next
Call SendData("PCER" & Index)
Call SendData("PARTY")
Unload Me
DoEvents
End Sub

Private Sub Command1_Click()
Unload Me
End Sub
Private Sub Command2_Click()
On Error Resume Next
Call SendData("EXPA")
Unload Me
End Sub
Private Sub Form_Load()
msg.Visible = True
Command2.Visible = False
Dim loopc As Integer
For loopc = 1 To 10
    Shape1(loopc).Visible = False
    Vida(loopc).Visible = False
    Label1(loopc).Visible = False
    Nick(loopc).Visible = False
    Cerrar(loopc).Visible = False
Next loopc
Num = 0
End Sub
