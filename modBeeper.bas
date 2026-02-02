Attribute VB_Name = "modBeeper"
Type WAVEFORMATEX
    wFormatTag As Integer
    nChannels As Integer
    nSamplesPerSec As Long
    nAvgBytesPerSec As Long
    nBlockAlign As Integer
    wBitsPerSample As Integer
    cbSize As Integer
End Type

Type WAVEHDR
    lpData As Long      ' Pointer to the actual byte array of audio
    dwBufferLength As Long
    dwBytesRecorded As Long
    dwUser As Long
    dwFlags As Long
    dwLoops As Long
    lpNext As Long
    reserved As Long
End Type

Const WHDR_BEGINLOOP = &H4
Const WHDR_ENDLOOP = &H8
Const WHDR_PREPARED = &H2

Declare Function waveOutOpen Lib "winmm.dll" (hWaveOut As Long, ByVal uDeviceID As Long, lpFormat As WAVEFORMATEX, ByVal dwCallback As Long, ByVal dwInstance As Long, ByVal dwFlags As Long) As Long
Declare Function waveOutPrepareHeader Lib "winmm.dll" (ByVal hWaveOut As Long, lpWaveOutHdr As WAVEHDR, ByVal uSize As Long) As Long
Declare Function waveOutWrite Lib "winmm.dll" (ByVal hWaveOut As Long, lpWaveOutHdr As WAVEHDR, ByVal uSize As Long) As Long
Declare Function waveOutReset Lib "winmm.dll" (ByVal hWaveOut As Long) As Long
Declare Function waveOutSetVolume Lib "winmm.dll" (ByVal hWaveOut As Long, ByVal dwVolume As Long) As Long
Declare Function waveOutClose Lib "winmm.dll" (ByVal hWaveOut As Long) As Long

Dim hWaveOut As Long
Dim waveHeader As WAVEHDR
Dim audioData(0 To 200) As Integer
Dim playing As Boolean

Sub InitAudioData()
    Dim i As Long
    Dim angle As Double
    Dim angleIncr As Double
    angle = 0
    angleIncr = 2# * 3.1415926536 * 441# / 44100#
    For i = 0 To 199
        audioData(i) = CInt(28000# * Sin(angle))
        angle = angle + angleIncr
    Next i
End Sub

Public Sub InitBeeper()
    Dim uResult As Long
    Dim wf As WAVEFORMATEX
    
    With wf
        .wFormatTag = 1 ' WAVE_FORMAT_PCM
        .nChannels = 1  ' Mono
        .nSamplesPerSec = 44100
        .wBitsPerSample = 16
        .nBlockAlign = (.nChannels * .wBitsPerSample) / 8
        .nAvgBytesPerSec = .nSamplesPerSec * .nBlockAlign
        .cbSize = 0 ' No extra data for PCM
    End With

    ' WAVE_MAPPER (-1) lets Windows choose the default output device
    uResult = waveOutOpen(hWaveOut, -1, wf, 0, 0, 0)
    
    If uResult = 0 Then
        Debug.Print "Audio device opened successfully. Handle: " & hWaveOut
    Else
        Debug.Print "Error opening audio: " & uResult
        Exit Sub
    End If
    
    InitAudioData
    
    With waveHeader
        .lpData = VarPtr(audioData(0))
        .dwBufferLength = UBound(audioData) + 1
        .dwFlags = WHDR_BEGINLOOP Or WHDR_ENDLOOP
        .dwLoops = &H7FFFFFFF
    End With
    
    result = waveOutPrepareHeader(hWaveOut, waveHeader, Len(waveHeader))
    waveOutSetVolume hWaveOut, 0
    waveOutWrite hWaveOut, waveHeader, Len(waveHeader)
    
    playing = False
End Sub

Public Sub BeeperPlay()
    If Not playing Then
        waveOutSetVolume hWaveOut, &HFFFF&
        playing = True
    End If
End Sub

Public Sub BeeperStop()
    If playing Then
        waveOutSetVolume hWaveOut, 0
        playing = False
    End If
End Sub

Public Sub CleanupBeeper()
    If hWaveOut > 0 Then
        waveOutReset hWaveOut
        waveOutClose hWaveOut
    End If
End Sub
