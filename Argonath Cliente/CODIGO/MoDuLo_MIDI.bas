Attribute VB_Name = "MoD_MIDI"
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


Option Explicit

'//DirectShow Objects
Public DSAudio  As IBasicAudio         'Basic Audio Objectt
Public DSEvent As IMediaEvent        'MediaEvent Object
Public DSControl As IMediaControl    'MediaControl Object
Public DSPosition As IMediaPosition 'MediaPosition Object

Public Const MIdi_Inicio = 6

Public CurMidi As String
Public LoopMidi As Byte '1 para repetir
Public IsPlayingCheck As Boolean

'Public GetStartTime As Long
'Public Offset As Long
'Public mtTime As Long
'Public mtLength As Double
'Public dTempo As Double

'Dim timesig As DMUS_TIMESIGNATURE
'Dim portcaps As DMUS_PORTCAPS

Dim msg As String
Dim time As Double
Dim Offset2 As Long
Dim ElapsedTime2 As Double
Dim fIsPaused As Boolean

Public Function TerminateEngine() As Boolean
On Error GoTo BailOut:

    If ObjPtr(DSControl) > 0 Then
        DSControl.Stop
    End If
                
    If ObjPtr(DSAudio) Then Set DSAudio = Nothing
    If ObjPtr(DSEvent) Then Set DSEvent = Nothing
    If ObjPtr(DSControl) Then Set DSControl = Nothing
    If ObjPtr(DSPosition) Then Set DSPosition = Nothing
                
    TerminateEngine = True
    Exit Function
BailOut:
    TerminateEngine = False
    'Debug.Print "ERROR: modDirectShow.TerminateEngine()"
    'Debug.Print "     ", Err.Number, Err.Description
End Function

Public Function LoadMP3(Archivo As String)
On Error GoTo BailOut:

    '//0. Any variables
    
    '//1. Destroy existing instances
        If Not (TerminateEngine() = True) Then GoTo BailOut:
        
    '//2. Setup a filter graph for the file
        Set DSControl = New FilgraphManager
        Call DSControl.RenderFile(Archivo)
    
    '//3. Setup the basic audio object
        Set DSAudio = DSControl
        DSAudio.Volume = 0
        DSAudio.Balance = 0
    
    '//4. Setup the media event and position objects
        Set DSEvent = DSControl
        Set DSPosition = DSControl
        If ObjPtr(DSPosition) Then DSPosition.Rate = 1#
        DSPosition.CurrentPosition = 0
        
    
    '//5. Done!

    LoadMP3 = True
    Exit Function
BailOut:
    LoadMP3 = False
    'Debug.Print "ERROR: modDirectShow.LoadMP3()"
    'Debug.Print "     ", Err.Number, Err.Description
End Function

Public Function SetPlayBackVolume(Volume As Long) As Boolean
On Error GoTo BailOut:
    
    '//Set the new volume
    If ObjPtr(DSControl) > 0 Then
        DSAudio.Volume = Volume * 40 ' makes it in the 0 to -4000 range (-4000 is almost silent)
    End If

    SetPlayBackVolume = True
    Exit Function
BailOut:
    SetPlayBackVolume = False
    'Debug.Print "ERROR: modDirectShow.SetPlayBackVolume()"
    'Debug.Print "     ", Err.Number, Err.Description
End Function

Public Function PlayMP3()
On Error GoTo BailOut:

    DSControl.Run

    PlayMP3 = True
    'Musica = 0
    Exit Function
BailOut:
    PlayMP3 = False
    'Debug.Print "ERROR: modDirectShow.PlayMP3()"
    'Debug.Print "     ", Err.Number, Err.Description
End Function

Public Function StopMP3()
On Error GoTo BailOut:
    
    DSControl.Stop
    DSPosition.CurrentPosition = 0 'set it back to the beginning

    StopMP3 = True
    'Musica = 1
    Exit Function
BailOut:
    StopMP3 = False
    'Debug.Print "ERROR: modDirectShow.StopMP3()"
    'Debug.Print "     ", Err.Number, Err.Description
End Function


'Public Sub CargarMIDI2(Archivo As String)

'If Musica = 1 Then Exit Sub

'On Error GoTo fin
    
'    If IsPlayingCheck Then Call StopMP3 'Stop_Midi
'    If Loader Is Nothing Then Set Loader = DirectX.DirectMusicLoaderCreate()
'    Set Seg = Loader.LoadSegment(Archivo)
        
   
        
'    Set Loader = Nothing 'Liberamos el cargador
    
    
    
'    Exit Sub
'fin:
'    LogError "Error producido en 'Public Sub CargarMIDI' " & Err.Description & " " & Err.Number & " " & Archivo

'End Sub

'Public Sub Stop_Midi2()

'On Error GoTo controlError

'If IsPlayingCheck Then
'     IsPlayingCheck = False
'     Seg.SetStartPoint (0)
'     Call Perf.Stop(Seg, SegState, 0, 0)
     'Seg.Unload
'     Call Perf.Reset(0)
'End If


'End Sub

'Public Sub Play_Midi2()
'If Musica = 1 Then Exit Sub
'On Error GoTo fin
        
    
 '   Set SegState = Perf.PlaySegment(Seg, 0, 0)
    
 '   IsPlayingCheck = True
'    Exit Sub
'fin:
'    LogError "Error producido en Public Sub Play_Midi()"

'End Sub

Function Sonando()
If Musica = 1 Then Exit Function
Sonando = (Perf.IsPlaying(Seg, SegState) = True)
End Function




