VERSION 5.00
Begin VB.Form frmCharInfo 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7965
   ClientLeft      =   225
   ClientTop       =   660
   ClientWidth     =   8625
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
   Picture         =   "frmCharInfo.frx":0000
   ScaleHeight     =   7965
   ScaleWidth      =   8625
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   3480
      Left            =   5040
      Picture         =   "frmCharInfo.frx":E0742
      ScaleHeight     =   3420
      ScaleWidth      =   2250
      TabIndex        =   25
      Top             =   1440
      Width           =   2310
   End
   Begin VB.CommandButton desc 
      Caption         =   "Petición"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1200
      MouseIcon       =   "frmCharInfo.frx":F9A14
      MousePointer    =   99  'Custom
      TabIndex        =   24
      Top             =   6960
      Width           =   1095
   End
   Begin VB.CommandButton Echar 
      Caption         =   "Echar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5160
      MouseIcon       =   "frmCharInfo.frx":F9B66
      MousePointer    =   99  'Custom
      TabIndex        =   23
      Top             =   6960
      Width           =   1095
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2520
      MouseIcon       =   "frmCharInfo.frx":F9CB8
      MousePointer    =   99  'Custom
      TabIndex        =   22
      Top             =   6960
      Width           =   1095
   End
   Begin VB.CommandButton Rechazar 
      Caption         =   "Rechazar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3840
      MouseIcon       =   "frmCharInfo.frx":F9E0A
      MousePointer    =   99  'Custom
      TabIndex        =   21
      Top             =   6960
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Cerrar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6480
      MouseIcon       =   "frmCharInfo.frx":F9F5C
      MousePointer    =   99  'Custom
      TabIndex        =   20
      Top             =   6960
      Width           =   1095
   End
   Begin VB.Frame rep 
      BackColor       =   &H00000000&
      Caption         =   "Reputación"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   1575
      Left            =   4920
      TabIndex        =   16
      Top             =   5160
      Width           =   3015
      Begin VB.Label reputacion 
         BackColor       =   &H00000000&
         Caption         =   "Reputación:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   1080
         Width           =   2655
      End
      Begin VB.Label criminales 
         BackColor       =   &H00000000&
         Caption         =   "Criminales asesinados:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   720
         Width           =   2655
      End
      Begin VB.Label Ciudadanos 
         BackColor       =   &H00000000&
         Caption         =   "Ciudadanos asesinados:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   360
         Width           =   2655
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Caption         =   "Clanes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   2535
      Left            =   960
      TabIndex        =   9
      Top             =   4200
      Width           =   3735
      Begin VB.Label faccion 
         BackColor       =   &H00000000&
         Caption         =   "Facción:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   2160
         Width           =   3495
      End
      Begin VB.Label integro 
         BackColor       =   &H00000000&
         Caption         =   "Clanes que integró:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   1800
         Width           =   3495
      End
      Begin VB.Label lider 
         BackColor       =   &H00000000&
         Caption         =   "Veces que fue lider:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   1440
         Width           =   3495
      End
      Begin VB.Label fundo 
         BackColor       =   &H00000000&
         Caption         =   "Fundó el clan:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   1080
         Width           =   3495
      End
      Begin VB.Label solicitudesRechazadas 
         BackColor       =   &H00000000&
         Caption         =   "Solicitudes rechazadas:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   720
         Width           =   3495
      End
      Begin VB.Label Solicitudes 
         BackColor       =   &H00000000&
         Caption         =   "Solicitudes para ingresar:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   360
         Width           =   3495
      End
   End
   Begin VB.Frame charinfo 
      BackColor       =   &H00000000&
      Caption         =   "Información General"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF8080&
      Height          =   3375
      Left            =   960
      TabIndex        =   0
      Top             =   600
      Width           =   3735
      Begin VB.Label status 
         BackColor       =   &H00000000&
         Caption         =   "Estado:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   2880
         Width           =   3495
      End
      Begin VB.Label Banco 
         BackColor       =   &H00000000&
         Caption         =   "Banco:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   2520
         Width           =   3495
      End
      Begin VB.Label Oro 
         BackColor       =   &H00000000&
         Caption         =   "Oro:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   2160
         Width           =   3495
      End
      Begin VB.Label Genero 
         BackColor       =   &H00000000&
         Caption         =   "Género:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   1440
         Width           =   3495
      End
      Begin VB.Label Raza 
         BackColor       =   &H00000000&
         Caption         =   "Raza:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   720
         Width           =   3495
      End
      Begin VB.Label Clase 
         BackColor       =   &H00000000&
         Caption         =   "Clase:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   1080
         Width           =   3495
      End
      Begin VB.Label Nivel 
         BackColor       =   &H00000000&
         Caption         =   "Nivel:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   1800
         Width           =   3495
      End
      Begin VB.Label Nombre 
         BackColor       =   &H00000000&
         Caption         =   "Nombre:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   3495
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Información del personaje"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   285
      Left            =   6030
      TabIndex        =   26
      Top             =   1050
      Visible         =   0   'False
      Width           =   2415
   End
End
Attribute VB_Name = "frmCharInfo"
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



Public frmmiembros As Boolean
Public frmsolicitudes As Boolean

Private Sub Aceptar_Click()
frmmiembros = False
frmsolicitudes = False
Call SendData("ACEPTARI" & Right(Nombre, Len(Nombre) - 8))
Unload frmGuildLeader
Call SendData("GLINFO")
Unload Me
End Sub

Private Sub Command1_Click()
Unload Me
End Sub


Public Sub parseCharInfo(ByVal Rdata As String)

If frmmiembros Then
    Rechazar.Visible = False
    Aceptar.Visible = False
    Echar.Visible = True
    Desc.Visible = False
Else
    Rechazar.Visible = True
    Aceptar.Visible = True
    Echar.Visible = False
    Desc.Visible = True
End If


'h$ = "CHRINFO" & UserName & ","
'h$ = h$ & MiUser.Raza & ","
'h$ = h$ & MiUser.Clase & ","
'h$ = h$ & MiUser.Genero & ","
'h$ = h$ & MiUser.Stats.ELV & ","
'h$ = h$ & MiUser.Stats.GLD & ","
'h$ = h$ & MiUser.Stats.Banco & ","
'h$ = h$ & MiUser.Reputacion.Promedio & ","


Nombre.Caption = "Nombre: " & ReadField(1, Rdata, 44)
Raza.Caption = "Raza: " & ReadField(2, Rdata, 44)
Clase.Caption = "Clase: " & ReadField(3, Rdata, 44)
Genero.Caption = "Genero: " & ReadField(4, Rdata, 44)
Nivel.Caption = "Nivel: " & ReadField(5, Rdata, 44)
Oro.Caption = "Oro: " & ReadField(6, Rdata, 44)
Banco.Caption = "Banco: " & ReadField(7, Rdata, 44)

Dim Y As Long, k As Long

Y = Val(ReadField(8, Rdata, 44))

If Y > 0 Then
    Status.Caption = "Estado: Ciudadano"
Else
    Status.Caption = "Estado: Criminal"
End If


'h$ = h$ & MiUser.GuildInfo.FundoClan & ","9
'h$ = h$ & MiUser.GuildInfo.EsGuildLeader & ","10
'h$ = h$ & MiUser.GuildInfo.Echadas & ","11
'h$ = h$ & MiUser.GuildInfo.Solicitudes & ","12
'h$ = h$ & MiUser.GuildInfo.solicitudesRechazadas & ","13
'h$ = h$ & MiUser.GuildInfo.VecesFueGuildLeader & ","14
'h$ = h$ & MiUser.GuildInfo.ClanesParticipo & ","15

'h$ = h$ & MiUser.GuildInfo.ClanFundado & ","16
'h$ = h$ & MiUser.GuildInfo.GuildName & ","17



Y = Val(ReadField(9, Rdata, 44))

solicitudes.Caption = "Solicitudes para ingresar: " & ReadField(12, Rdata, 44)
solicitudesRechazadas.Caption = "Solicitudes rechazadas: " & ReadField(13, Rdata, 44)


If Y = 1 Then
    fundo.Caption = "Fundó el clan: " & ReadField(16, Rdata, 44)
Else
    fundo.Caption = "Fundó el clan: Ninguno"
End If


lider.Caption = "Veces que fue lider: " & ReadField(14, Rdata, 44)
integro.Caption = "Clanes que integró: " & ReadField(15, Rdata, 44)

'h$ = h$ & MiUser.faccion.ArmadaReal & "," 18
'h$ = h$ & MiUser.faccion.FuerzasCaos & "," 19
'h$ = h$ & MiUser.faccion.CiudadanosMatados & "," 20
'h$ = h$ & MiUser.faccion.CriminalesMatados 21

Y = Val(ReadField(18, Rdata, 44))

If Y = 1 Then
    faccion.Caption = "Facción: Ejercito Real"
Else
    k = Val(ReadField(19, Rdata, 44))
    If k = 1 Then
        faccion.Caption = "Facción: Fuerzas del caos"
    Else
        faccion.Caption = "Facción: Ninguna"
    End If
End If

Ciudadanos.Caption = "Ciudadanos asesinados: " & ReadField(20, Rdata, 44)
criminales.Caption = "Criminales asesinados: " & ReadField(21, Rdata, 44)
reputacion.Caption = "Reputación: " & Val(ReadField(8, Rdata, 44))
Me.Show vbModeless, frmMain


End Sub

Private Sub desc_Click()
Call SendData("ENVCOMEN" & Right(Nombre, Len(Nombre) - 8))
End Sub

Private Sub Echar_Click()
Call SendData("ECHARCLA" & Right(Nombre, Len(Nombre) - 8))
frmmiembros = False
frmsolicitudes = False
Unload frmGuildLeader
Call SendData("GLINFO")
Unload Me
End Sub

Private Sub Rechazar_Click()
Call SendData("RECHAZAR" & Right(Nombre, Len(Nombre) - 8))
frmmiembros = False
frmsolicitudes = False
Unload frmGuildLeader
Call SendData("GLINFO")
Unload Me
End Sub

