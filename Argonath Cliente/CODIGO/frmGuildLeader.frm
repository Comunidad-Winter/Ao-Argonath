VERSION 5.00
Begin VB.Form frmGuildLeader 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Administración del Clan"
   ClientHeight    =   7035
   ClientLeft      =   3375
   ClientTop       =   1455
   ClientWidth     =   5970
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmGuildLeader.frx":0000
   ScaleHeight     =   7035
   ScaleWidth      =   5970
   Begin VB.CommandButton Command8 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      Height          =   495
      Left            =   3000
      MouseIcon       =   "frmGuildLeader.frx":88F5E
      MousePointer    =   99  'Custom
      TabIndex        =   16
      Top             =   6315
      Width           =   2775
   End
   Begin VB.CommandButton Command7 
      Caption         =   "Propuestas de paz"
      Height          =   495
      Left            =   3015
      MouseIcon       =   "frmGuildLeader.frx":890B0
      MousePointer    =   99  'Custom
      TabIndex        =   15
      Top             =   5700
      Width           =   2775
   End
   Begin VB.CommandButton Command6 
      Caption         =   "Editar URL de la web del clan"
      Height          =   495
      Left            =   3015
      MouseIcon       =   "frmGuildLeader.frx":89202
      MousePointer    =   99  'Custom
      TabIndex        =   14
      Top             =   5085
      Width           =   2775
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Editar Codex o Descripcion"
      Height          =   495
      Left            =   3000
      MouseIcon       =   "frmGuildLeader.frx":89354
      MousePointer    =   99  'Custom
      TabIndex        =   13
      Top             =   4485
      Width           =   2775
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Detalles"
      Height          =   375
      Left            =   150
      MouseIcon       =   "frmGuildLeader.frx":894A6
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   5940
      Width           =   2655
   End
   Begin VB.ListBox solicitudes 
      Height          =   1230
      ItemData        =   "frmGuildLeader.frx":895F8
      Left            =   150
      List            =   "frmGuildLeader.frx":895FA
      TabIndex        =   10
      Top             =   4620
      Width           =   2655
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Actualizar"
      Height          =   375
      Left            =   150
      MouseIcon       =   "frmGuildLeader.frx":895FC
      MousePointer    =   99  'Custom
      TabIndex        =   9
      Top             =   3780
      Width           =   5610
   End
   Begin VB.TextBox txtguildnews 
      Height          =   735
      Left            =   180
      MultiLine       =   -1  'True
      TabIndex        =   8
      Top             =   2925
      Width           =   5595
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Detalles"
      Height          =   330
      Left            =   3150
      MouseIcon       =   "frmGuildLeader.frx":8974E
      MousePointer    =   99  'Custom
      TabIndex        =   7
      Top             =   2160
      Width           =   2655
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Detalles"
      Height          =   330
      Left            =   150
      MouseIcon       =   "frmGuildLeader.frx":898A0
      MousePointer    =   99  'Custom
      TabIndex        =   6
      Top             =   2175
      Width           =   2655
   End
   Begin VB.ListBox members 
      Height          =   1425
      ItemData        =   "frmGuildLeader.frx":899F2
      Left            =   3165
      List            =   "frmGuildLeader.frx":899F4
      TabIndex        =   5
      Top             =   645
      Width           =   2655
   End
   Begin VB.ListBox guildslist 
      Height          =   1425
      ItemData        =   "frmGuildLeader.frx":899F6
      Left            =   180
      List            =   "frmGuildLeader.frx":899F8
      TabIndex        =   4
      Top             =   645
      Width           =   2610
   End
   Begin VB.Frame Frame3 
      Caption         =   "Clanes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   6045
      TabIndex        =   3
      Top             =   675
      Width           =   2895
   End
   Begin VB.Frame txtnews 
      Caption         =   "GuildNews"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   6225
      TabIndex        =   2
      Top             =   2850
      Width           =   5775
   End
   Begin VB.Frame Frame2 
      Caption         =   "Miembros"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   8940
      TabIndex        =   1
      Top             =   825
      Width           =   2895
   End
   Begin VB.Frame Frame1 
      Caption         =   "Solicitudes de ingreso"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   7020
      TabIndex        =   0
      Top             =   4605
      Width           =   2895
   End
   Begin VB.Label Miembros 
      BackStyle       =   0  'Transparent
      Caption         =   "El clan cuenta con x miembros"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   210
      TabIndex        =   12
      Top             =   6405
      Width           =   2535
   End
End
Attribute VB_Name = "frmGuildLeader"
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

Private Sub Command1_Click()

frmCharInfo.frmsolicitudes = True
Call SendData("1HRINFO<" & solicitudes.List(solicitudes.ListIndex))

'Unload Me

End Sub

Private Sub Command2_Click()

frmCharInfo.frmmiembros = True
Call SendData("1HRINFO<" & members.List(members.ListIndex))

'Unload Me

End Sub

Private Sub Command3_Click()

Dim k$

k$ = Replace(txtguildnews, vbCrLf, "º")

Call SendData("ACTGNEWS" & k$)

End Sub

Private Sub Command4_Click()

frmGuildBrief.EsLeader = True
Call SendData("CLANDETAILS" & guildslist.List(guildslist.ListIndex))

'Unload Me

End Sub

Private Sub Command5_Click()

Call frmGuildDetails.Show(vbModal, frmGuildLeader)

'Unload Me

End Sub

Private Sub Command6_Click()
Call frmGuildURL.Show(vbModeless, frmGuildLeader)
'Unload Me
End Sub

Private Sub Command7_Click()
Call SendData("ENVPROPP")
End Sub

Private Sub Command8_Click()
Unload Me
frmMain.SetFocus
End Sub


Public Sub ParseLeaderInfo(ByVal Data As String)

If Me.Visible Then Exit Sub

Dim r%, t%

r% = Val(ReadField(1, Data, Asc("¬")))

For t% = 1 To r%
    guildslist.AddItem ReadField(1 + t%, Data, Asc("¬"))
Next t%

r% = Val(ReadField(t% + 1, Data, Asc("¬")))
Miembros.Caption = "El clan cuenta con " & r% & " miembros."

Dim k%

For k% = 1 To r%
    members.AddItem ReadField(t% + 1 + k%, Data, Asc("¬"))
Next k%

txtguildnews = Replace(ReadField(t% + k% + 1, Data, Asc("¬")), "º", vbCrLf)

t% = t% + k% + 2

r% = Val(ReadField(t%, Data, Asc("¬")))

For k% = 1 To r%
    solicitudes.AddItem ReadField(t% + k%, Data, Asc("¬"))
Next k%

Me.Show vbModeless, frmMain

End Sub

Private Sub Form_Deactivate()
'Me.SetFocus
End Sub

