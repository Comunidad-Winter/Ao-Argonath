VERSION 5.00
Begin VB.Form frmHora 
   Caption         =   "Hora de Argonath"
   ClientHeight    =   6465
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7905
   LinkTopic       =   "Form1"
   ScaleHeight     =   6465
   ScaleWidth      =   7905
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrHora 
      Interval        =   500
      Left            =   3600
      Top             =   720
   End
   Begin VB.Label lblSegundos 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   2640
      TabIndex        =   3
      Top             =   1080
      Width           =   615
   End
   Begin VB.Label lblMinutos 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   1800
      TabIndex        =   2
      Top             =   1080
      Width           =   615
   End
   Begin VB.Label lblHoras 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      Height          =   255
      Left            =   960
      TabIndex        =   1
      Top             =   1080
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "La hora actual en Argonath es:"
      Height          =   255
      Left            =   840
      TabIndex        =   0
      Top             =   600
      Width           =   2535
   End
End
Attribute VB_Name = "frmHora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub tmrHora_Timer()
    
    If frmHora.lblSegundos.Caption < 60 Then
        frmHora.lblSegundos.Caption = frmHora.lblSegundos.Caption + 1
    Else
        If frmHora.lblMinutos.Caption < 60 Then
            frmHora.lblMinutos.Caption = frmHora.lblMinutos.Caption + 1
        Else
            If frmHora.lblHoras.Caption < 24 Then
                frmHora.lblHoras.Caption = frmHora.lblHoras.Caption + 1
            Else
                frmHora.lblHoras.Caption = 0
            End If
            frmHora.lblMinutos.Caption = 0
        End If
        frmHora.lblSegundos.Caption = 0
    End If
End Sub
