VERSION 5.00
Begin VB.Form frmEnviar 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1725
   ClientLeft      =   7200
   ClientTop       =   1980
   ClientWidth     =   4080
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1725
   ScaleWidth      =   4080
   Begin VB.CommandButton cmdEnviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   1050
      TabIndex        =   2
      Top             =   1050
      Width           =   1860
   End
   Begin VB.TextBox txtEnviar 
      Height          =   330
      Left            =   120
      TabIndex        =   0
      Top             =   435
      Width           =   3795
   End
   Begin VB.Label lblEnviar 
      Caption         =   "Escribe tu mensaje aquí:"
      Height          =   300
      Left            =   150
      TabIndex        =   1
      Top             =   150
      Width           =   2445
   End
End
Attribute VB_Name = "frmEnviar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdEnviar_Click()

    Select Case UCase(frmEnviar.Caption)
        Case "MENSAJE DE CLAN"
            SendData ("/CMSG " & txtEnviar.Text)
        Case "DUELO"
            SendData ("/DUELO " & txtEnviar.Text)
    End Select
    
    txtEnviar.Text = ""
    frmEnviar.Hide
    
End Sub

Private Sub txtEnviar_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Call cmdEnviar_Click
    End If
End Sub
