VERSION 5.00
Begin VB.Form frmOpciones 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3810
   ClientLeft      =   3690
   ClientTop       =   2385
   ClientWidth     =   4710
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
   Icon            =   "frmOpciones.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmOpciones.frx":0152
   ScaleHeight     =   254
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   314
   Begin VB.HScrollBar ScrlVolume 
      Height          =   255
      Left            =   960
      Max             =   0
      Min             =   -100
      TabIndex        =   4
      Top             =   1080
      Width           =   2775
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cerrar"
      Height          =   345
      Left            =   960
      MouseIcon       =   "frmOpciones.frx":3B194
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   2895
      Width           =   2790
   End
   Begin VB.CommandButton Command1 
      Caption         =   "FX Activados"
      Height          =   345
      Index           =   1
      Left            =   960
      MouseIcon       =   "frmOpciones.frx":3B2E6
      MousePointer    =   99  'Custom
      TabIndex        =   1
      Top             =   1920
      Width           =   2790
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Musica Activada"
      Height          =   345
      Index           =   0
      Left            =   960
      MouseIcon       =   "frmOpciones.frx":3B438
      MousePointer    =   99  'Custom
      TabIndex        =   0
      Top             =   1440
      Width           =   2790
   End
   Begin VB.Label lblmisc 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Volumen"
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
      Left            =   960
      TabIndex        =   5
      Top             =   840
      Width           =   750
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Opciones"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   960
      TabIndex        =   3
      Top             =   105
      Visible         =   0   'False
      Width           =   2775
   End
End
Attribute VB_Name = "frmOpciones"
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



Private Sub Command1_Click(Index As Integer)

Call PlayWaveDS(SND_CLICK)

Select Case Index
    Case 0
        If Musica = 0 Then
            Musica = 1
            Command1(0).Caption = "Musica Desactivada"
            Call StopMP3
            'Stop_Midi
        Else
            Musica = 0
            Command1(0).Caption = "Musica Activada"
            'Call CargarMIDI(DirMidi & "2.mid")
            'Play_Midi
            Call LoadMP3(DirMidi & "2.mp3")
            Call PlayMP3
            
        End If
    Case 1
    
        If Fx = 0 Then
            Fx = 1
            Command1(1).Caption = "FX Desactivados"
            
        Else
            Fx = 0
            Command1(1).Caption = "FX Activados"
        End If
End Select
End Sub

Private Sub Command2_Click()
Me.Visible = False
End Sub

Private Sub Form_Load()
If Musica = 0 Then
    Command1(0).Caption = "Musica Activada"
Else
    Command1(0).Caption = "Musica Desactivada"
End If

If Fx = 0 Then
    Command1(1).Caption = "FX Activados"
Else
    Command1(1).Caption = "FX Desactivados"
End If

End Sub


Function RandomNumber(ByVal LowerBound As Variant, ByVal UpperBound As Variant) As Single

Randomize Timer

RandomNumber = (UpperBound - LowerBound + 1) * Rnd + LowerBound

End Function

Private Sub ScrlVolume_Change()
    lblmisc(3).Caption = "Volumen: " & 100 + ScrlVolume.value & "%"
    MoD_MIDI.SetPlayBackVolume (ScrlVolume.value)
End Sub
