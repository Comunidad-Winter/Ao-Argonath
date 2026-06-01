VERSION 5.00
Begin VB.Form frmInforma 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4950
   ClientLeft      =   2625
   ClientTop       =   2220
   ClientWidth     =   5805
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmInforrma.frx":0000
   ScaleHeight     =   4950
   ScaleWidth      =   5805
   Begin VB.CommandButton cmdInforma 
      Caption         =   "Cerrar"
      Height          =   420
      Left            =   405
      TabIndex        =   1
      Top             =   4110
      Width           =   4995
   End
   Begin VB.Label txtInforma 
      BackStyle       =   0  'Transparent
      Caption         =   "Texto"
      ForeColor       =   &H00FFFFFF&
      Height          =   3405
      Left            =   495
      TabIndex        =   0
      Top             =   345
      Width           =   4785
   End
End
Attribute VB_Name = "frmInforma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdInforma_Click()
    frmInforma.Hide
End Sub
