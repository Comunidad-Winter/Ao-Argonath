VERSION 5.00
Begin VB.Form frmCaceria 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   8085
   ClientLeft      =   1185
   ClientTop       =   -105
   ClientWidth     =   6390
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmCaceria.frx":0000
   ScaleHeight     =   539
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   426
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command1 
      Caption         =   "Ir de caza"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      MouseIcon       =   "frmCaceria.frx":A79DA
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   7200
      Visible         =   0   'False
      Width           =   1560
   End
   Begin VB.TextBox MiMensaje 
      BackColor       =   &H00404040&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   345
      Index           =   0
      Left            =   480
      TabIndex        =   2
      Top             =   720
      Visible         =   0   'False
      Width           =   5400
   End
   Begin VB.TextBox MiMensaje 
      BackColor       =   &H00404040&
      ForeColor       =   &H80000005&
      Height          =   6135
      Index           =   1
      Left            =   480
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   720
      Visible         =   0   'False
      Width           =   5400
   End
   Begin VB.ListBox List 
      BackColor       =   &H00404040&
      ForeColor       =   &H80000005&
      Height          =   5910
      Left            =   480
      TabIndex        =   5
      Top             =   720
      Width           =   5430
   End
   Begin VB.TextBox Text 
      BackColor       =   &H00000000&
      ForeColor       =   &H80000005&
      Height          =   6105
      Index           =   0
      Left            =   480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   4
      Text            =   "frmCaceria.frx":A7B2C
      Top             =   720
      Visible         =   0   'False
      Width           =   5430
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cerrar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4320
      MouseIcon       =   "frmCaceria.frx":A7B32
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7200
      Width           =   1560
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Ver lista"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2400
      MouseIcon       =   "frmCaceria.frx":A7C84
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7200
      Width           =   1560
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "RECOMPENSAS"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   195
      Left            =   2640
      TabIndex        =   7
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mensaje"
      ForeColor       =   &H8000000E&
      Height          =   195
      Left            =   480
      TabIndex        =   6
      Top             =   1080
      Visible         =   0   'False
      Width           =   600
   End
End
Attribute VB_Name = "frmCaceria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public ForoIndex As Integer

Private Sub Command1_Click()
Dim Aquien As String

Aquien = Right$(List.Text, Len(List.Text) - 15)

SendData "CAZA" & Aquien

MiMensaje(0).Visible = False
MiMensaje(1).Visible = False
Command1.Visible = False
Label1.Visible = False
Label2.Visible = False
Dim i
For Each i In Text
    i.Visible = False
Next
List.Visible = True

End Sub

Private Sub Command2_Click()
frmCaceria.Hide
Unload Me
End Sub

Private Sub Command3_Click()

MiMensaje(0).Visible = False
MiMensaje(1).Visible = False
Command1.Visible = False
Label1.Visible = False
Label2.Visible = False
Dim i
For Each i In Text
    i.Visible = False
Next
List.Visible = True
End Sub

Private Sub Form_Deactivate()
Me.SetFocus
End Sub


Private Sub List_Click()
List.Visible = False
Text(List.ListIndex).Visible = True
Command1.Visible = True
End Sub

Private Sub MiMensaje_Change(Index As Integer)
If Len(MiMensaje(0).Text) <> 0 And Len(MiMensaje(1).Text) <> 0 Then
Command1.Visible = True
End If

End Sub
