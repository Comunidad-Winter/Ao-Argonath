VERSION 5.00
Begin VB.Form frmPAK 
   Caption         =   "Form1"
   ClientHeight    =   3930
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5760
   LinkTopic       =   "Form1"
   ScaleHeight     =   3930
   ScaleWidth      =   5760
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox List1 
      Height          =   3570
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   5760
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Extraer"
      Default         =   -1  'True
      Enabled         =   0   'False
      Height          =   330
      Left            =   4365
      TabIndex        =   0
      Top             =   3585
      Width           =   1410
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Label1"
      Height          =   195
      Left            =   15
      TabIndex        =   2
      Top             =   3630
      Width           =   480
   End
End
Attribute VB_Name = "frmPAK"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'_________________________________________________________________
'
'dx_lib32: Ejemplo de lectura de un archivo PAK y extraccion de
'sus archivos.
'
'04 de junio de 2004 - José Miguel Sánchez Fernández
'
'Visita: http://www.dx_lib32.es.vg
'_________________________________________________________________
'
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As String) As Long
Private Const LB_FINDSTRING = &H18F

Dim List() As FilePacked            'Esta variable guarda el listado de archivos del paquete.
Dim Files As Long                   'Guarda el numero de archivos que hay en el paquete.
Dim Size As Long                    'Guarda el tamaño en KiloBytes del conjunto de archivos del paquete.
Dim Ret As Long                     'Guarda el valor devuelto por las funciones.
Dim PAK As String                   'Guarda la ruta de acceso al archivo paquete.

Dim m_System As dx_System_class     'Objeto que accede a dx_System.

Private Sub Command1_Click()

End Sub

Public Sub Form_Load()
On Error GoTo ErrOut

Set m_System = New dx_System_class

'Utilizamos la ventana de abrir archivo para buscar un paquete para su lectura:
'PAK = m_System.DLG_OpenFile(Me.hwnd, "Archivos PAK (*.pak)|*.pak|Todos los archivos (*.*)|*.*", "Abrir archivo PAK", App.Path)
'If PAK = vbNullString Then End

PAK = App.Path & "/Graficos.pak"

'Leemos el contenido del paquete:
Ret = m_System.PAK_Load(PAK, List(), Files, Size)

If Ret = 0 Or Ret = 2 Then GoTo ErrOut

'Mostramos el tamaño en memoria del paquete y el numero de archivos:
Label1.Caption = Files & " archivos en " & Int(Size / 1024 ^ 2) & " Mb (" & Size & " Kb)"

'Metemos los datos de la lista en el listbox:
For i = 0 To UBound(List)
    List1.AddItem List(i).FileName, i
    DoEvents
Next i

Exit Sub

ErrOut:
MsgBox "Error leyendo paquete.", vbCritical, Me.Caption
End
End Sub

'Extrae el archivo del paquete:
Public Sub Abrir_PAK(FileName As String)
On Error GoTo ErrOut
Dim Posicion As Integer

Posicion = SendMessage(List1.hwnd, LB_FINDSTRING, -1, FileName)
List1.Selected(Posicion) = True

'Obtenemos la ruta y nombre de acceso al archivo dentro del paquete:
FileName = List(List1.ListIndex).FileName

'Obtenemos solo el nombre del archivo:
FileName = Get_FileName(FileName)

FileName = App.Path & "/Graficos/" & FileName
'Utilizamos la ventana de guardar archivo para indicar donde extraemos el archivo:

'Extraemo al disco el archivo:
Ret = m_System.PAK_ExtractFile(PAK, List(List1.ListIndex), FileName)

If Ret = 0 Then GoTo ErrOut

Exit Sub

ErrOut:
MsgBox "Error extrayendo archivo.", vbCritical, Me.Caption
End Sub

'Extrae el nombre del archivo de la ruta de acceso del paquete:
Public Function Get_FileName(FileName As String) As String
   Dim i As Integer
   Dim j As Integer
   
   i = 0
   j = 0
   
   i = InStr(FileName, "/")
   Do While i <> 0
      j = i
      i = InStr(j + 1, FileName, "/")
   Loop
   
   If j = 0 Then
      Get_FileName = ""
   Else
      Get_FileName = Right$(FileName, Len(FileName) - j)
   End If
End Function

Public Sub list1_Click()
Command1.Enabled = True
End Sub

