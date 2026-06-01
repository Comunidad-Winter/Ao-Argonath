VERSION 5.00
Begin VB.Form frmInforma2 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2400
   ClientLeft      =   2745
   ClientTop       =   3285
   ClientWidth     =   5475
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmInforma2.frx":0000
   ScaleHeight     =   2400
   ScaleWidth      =   5475
   Begin VB.CommandButton cmdInforma 
      Caption         =   "Cerrar"
      Height          =   420
      Left            =   360
      TabIndex        =   0
      Top             =   1680
      Width           =   4755
   End
   Begin VB.Label txtInforma 
      BackStyle       =   0  'Transparent
      Caption         =   "Texto"
      ForeColor       =   &H00FFFFFF&
      Height          =   1350
      Left            =   255
      TabIndex        =   1
      Top             =   255
      Width           =   4935
   End
End
Attribute VB_Name = "frmInforma2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdInforma_Click()
    frmInforma2.Hide
End Sub

