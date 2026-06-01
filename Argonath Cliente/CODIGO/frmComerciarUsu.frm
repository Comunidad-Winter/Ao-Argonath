VERSION 5.00
Begin VB.Form frmComerciarUsu 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6915
   ClientLeft      =   2535
   ClientTop       =   1125
   ClientWidth     =   7290
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmComerciarUsu.frx":0000
   ScaleHeight     =   440.281
   ScaleMode       =   0  'User
   ScaleWidth      =   486
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command2 
      Caption         =   "Cerrar"
      Height          =   375
      Left            =   5325
      TabIndex        =   12
      Top             =   495
      Width           =   1275
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      Caption         =   "Ofrecer"
      ForeColor       =   &H00FFFFFF&
      Height          =   5550
      Left            =   3840
      TabIndex        =   6
      Top             =   885
      Width           =   2895
      Begin VB.OptionButton optQue 
         BackColor       =   &H00000000&
         Caption         =   "Oro"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   1
         Left            =   1440
         TabIndex        =   14
         Top             =   240
         Width           =   915
      End
      Begin VB.OptionButton optQue 
         BackColor       =   &H00000000&
         Caption         =   "Objeto"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   13
         Top             =   240
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.TextBox txtCant 
         Height          =   285
         Left            =   1320
         TabIndex        =   9
         Text            =   "1"
         Top             =   4560
         Width           =   1215
      End
      Begin VB.CommandButton cmdOfrecer 
         Caption         =   "Ofrecer"
         Height          =   375
         Left            =   180
         TabIndex        =   8
         Top             =   4920
         Width           =   2490
      End
      Begin VB.ListBox List1 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3960
         Left            =   195
         TabIndex        =   7
         Top             =   480
         Width           =   2490
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Cantidad:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   10
         Top             =   4560
         Width           =   915
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Respuesta"
      ForeColor       =   &H00FFFFFF&
      Height          =   5520
      Left            =   600
      TabIndex        =   1
      Top             =   915
      Width           =   2895
      Begin VB.CommandButton cmdRechazar 
         Caption         =   "Rechazar"
         Enabled         =   0   'False
         Height          =   375
         Left            =   1560
         TabIndex        =   11
         Top             =   4920
         Width           =   1230
      End
      Begin VB.CommandButton cmdAceptar 
         Caption         =   "Aceptar"
         Enabled         =   0   'False
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   4920
         Width           =   1230
      End
      Begin VB.ListBox List2 
         BackColor       =   &H00E0E0E0&
         Height          =   3960
         Left            =   195
         TabIndex        =   2
         Top             =   465
         Width           =   2490
      End
      Begin VB.Label Label3 
         BackColor       =   &H00000000&
         Caption         =   "Cantidad: 0"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   3
         Top             =   4560
         Width           =   2535
      End
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00000000&
      ForeColor       =   &H00000000&
      Height          =   540
      Left            =   720
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   0
      Top             =   360
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label lblEstadoResp 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Esperando respuesta..."
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2385
      TabIndex        =   5
      Top             =   540
      Visible         =   0   'False
      Width           =   2490
   End
End
Attribute VB_Name = "frmComerciarUsu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'
'
'[Alejo]

Private Sub cmdAceptar_Click()
Call SendData("COMUSUOK")
End Sub

Private Sub cmdOfrecer_Click()

If optQue(0).value = True Then
    If List1.ListIndex < 0 Then Exit Sub
    If List1.ItemData(List1.ListIndex) <= 0 Then Exit Sub
    
'    If Val(txtCant.Text) > List1.ItemData(List1.ListIndex) Or _
'        Val(txtCant.Text) <= 0 Then Exit Sub
ElseIf optQue(1).value = True Then
'    If Val(txtCant.Text) > UserGLD Then
'        Exit Sub
'    End If
End If

If optQue(0).value = True Then
    Call SendData("OFRECER" & List1.ListIndex + 1 & "," & Trim(Val(txtCant.Text)))
ElseIf optQue(1).value = True Then
    Call SendData("OFRECER" & FLAGORO & "," & Trim(Val(txtCant.Text)))
Else
    Exit Sub
End If

lblEstadoResp.Visible = True

End Sub

Private Sub cmdRechazar_Click()
Call SendData("COMUSUNO")
End Sub

Private Sub Command2_Click()
Call SendData("FINCOMUSU")

End Sub

Private Sub Form_Deactivate()
Me.SetFocus
'Picture1.SetFocus

End Sub

Private Sub Form_Load()
'Carga las imagenes...?
lblEstadoResp.Visible = False


End Sub

Private Sub Form_LostFocus()
Me.SetFocus
'Picture1.SetFocus

End Sub

Private Sub list1_Click()
DibujaGrh UserInventory(List1.ListIndex + 1).GrhIndex

End Sub

Public Sub DibujaGrh(Grh As Integer)
Dim SR As RECT, DR As RECT

SR.Left = 0
SR.Top = 0
SR.Right = 32
SR.Bottom = 32

DR.Left = 0
DR.Top = 0
DR.Right = 32
DR.Bottom = 32

Call DrawGrhtoHdc(Picture1.hwnd, Picture1.Hdc, Grh, SR, DR)

End Sub

Private Sub List2_Click()
If List2.ListIndex >= 0 Then
    DibujaGrh OtroInventario(List2.ListIndex + 1).GrhIndex
    Label3.Caption = "Cantidad: " & List2.ItemData(List2.ListIndex)
    cmdAceptar.Enabled = True
    cmdRechazar.Enabled = True
Else
    cmdAceptar.Enabled = False
    cmdRechazar.Enabled = False
End If

End Sub

Private Sub optQue_Click(Index As Integer)
Select Case Index
Case 0
    List1.Enabled = True
Case 1
    List1.Enabled = False
End Select

End Sub

Private Sub txtCant_KeyDown(KeyCode As Integer, Shift As Integer)
If Not ((KeyCode >= 48 And KeyCode <= 57) Or KeyCode = vbKeyBack Or _
        KeyCode = vbKeyDelete Or (KeyCode >= 37 And KeyCode <= 40)) Then
    'txtCant = KeyCode
    KeyCode = 0
End If

End Sub

Private Sub txtCant_KeyPress(KeyAscii As Integer)
If Not ((KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = vbKeyBack Or _
        KeyAscii = vbKeyDelete Or (KeyAscii >= 37 And KeyAscii <= 40)) Then
    'txtCant = KeyCode
    KeyAscii = 0
End If

End Sub

'[/Alejo]

