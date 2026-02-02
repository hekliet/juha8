Attribute VB_Name = "modMain"
Option Explicit

Public ExitApp As Boolean

Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Declare Sub GetSystemTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
Declare Function GetKeyboardState Lib "user32" (pbKeyState As Byte) As Long

Const InstrsPerLoop As Long = 1000&

Public pixel() As Long
Dim DisplayW As Long, DisplayH As Long
Dim StartTime As Double
Dim frames As Long
Dim EmulationStarted As Boolean
Dim RequestRefresh As Long
Dim KeyPressed(0 To 15) As Boolean
Dim KeyCodes As Variant

Public Function GetEpochFloat() As Double
    Dim st As SYSTEMTIME
    Dim vDate As Date
    Dim dblSeconds As Double
    
    ' 1. Get current UTC time with millisecond precision
    GetSystemTime st
    
    ' 2. Convert the API structure to a standard VB6 Date
    vDate = DateSerial(st.wYear, st.wMonth, st.wDay) + _
            TimeSerial(st.wHour, st.wMinute, st.wSecond)
            
    ' 3. Calculate seconds between VB6 Epoch (1899) and Unix Epoch (1970)
    '    The difference is exactly 25569 days.
    '    We add the milliseconds as a decimal.
    dblSeconds = (vDate - #1/1/1970#) * 86400
    dblSeconds = dblSeconds + (st.wMilliseconds / 1000)
    
    GetEpochFloat = dblSeconds
End Function

Sub TVNoise()
    Dim x As Long, y As Long, i As Long
    i = 0
    For y = 0 To DisplayH - 1
    For x = 0 To DisplayW - 1
        If Rnd() < 0.375 Then pixel(i) = 0 Else pixel(i) = &HCCCCCC
        i = i + 1
    Next
    Next
End Sub

Sub BlitPixels()
    Dim i As Long
    For i = 0 To DisplayW * DisplayH - 1
        frmMain.pxl(i).BackColor = pixel(i)
    Next
End Sub

Sub BlitChip8Display()
    Dim i As Long
    For i = 0 To DisplayW * DisplayH - 1
        If c8_Display(i) = 1 Then
            frmMain.pxl(i).BackColor = &HCCCCCC
        Else
            frmMain.pxl(i).BackColor = 0&
        End If
    Next
End Sub

Sub SetUpPixels(w As Long, h As Long, Left As Long, Top As Long, Optional pxlw As Long = 135, Optional pxlh As Long = 135)
    Dim x As Long, y As Long, i As Long
    
    DisplayW = w: DisplayH = h
    ReDim pixel(0 To w * h - 1) As Long
    
    With frmMain
        .pbContainer.Move Left, Top, w * pxlw, h * pxlh
        
        i = 0
        For y = 0 To h - 1
        For x = 0 To w - 1
            If y = 0 And x = 0 Then GoTo Skip
            
            Load .pxl(i)
            .pxl(i).Move x * .pxl(0).Width, y * .pxl(0).height
            .pxl(i).Visible = True
Skip:
            i = i + 1
        Next
        Next
    End With
End Sub

Sub DismountPixels()
    Dim i As Long
    For i = 1 To DisplayW * DisplayH - 1
        Unload frmMain.pxl(i)
    Next
    ReDim pixel(0 To 0) As Long
End Sub

Public Sub TimerProc()
    If Not EmulationStarted Then
        TVNoise
        BlitPixels
    ElseIf RequestRefresh > 0 Then
        BlitChip8Display
        RequestRefresh = RequestRefresh - 1
    End If
    frames = frames + 1
End Sub

Sub UpdateKeyPressed()
    Dim keyState(0 To 255) As Byte
    Dim i As Long
    
    ' Fill the array with the current state of all 256 virtual keys
    GetKeyboardState keyState(0)
        
    For i = 0 To 15
        If (keyState(KeyCodes(i)) And &H80) <> 0 Then
            KeyPressed(i) = True
        Else
            KeyPressed(i) = False
        End If
    Next
    
    If (keyState(vbKeyUp) And &H80) <> 0 Then
        KeyPressed(2) = True
    End If
    If (keyState(vbKeyDown) And &H80) <> 0 Then
        KeyPressed(8) = True
    End If
    If (keyState(vbKeyLeft) And &H80) <> 0 Then
        KeyPressed(4) = True
    End If
    If (keyState(vbKeyRight) And &H80) <> 0 Then
        KeyPressed(6) = True
    End If
    If (keyState(vbKeySpace) And &H80) <> 0 Then
        KeyPressed(5) = True
    End If
End Sub

Public Function IsKeyPressed(code As Long)
    IsKeyPressed = KeyPressed(code)
End Function

Public Function GetAnyKey()
    Dim i As Long
    For i = 0 To 15
        If KeyPressed(i) Then
            GetAnyKey = i
            Exit Function
        End If
    Next i
    GetAnyKey = -1
End Function

Sub InitKeyMap()
    KeyCodes = Array( _
        vbKey0, vbKey1, vbKey2, vbKey3, _
        vbKey4, vbKey5, vbKey6, vbKey7, _
        vbKey8, vbKey9, vbKeyA, vbKeyB, _
        vbKeyC, vbKeyD, vbKeyE, vbKeyF _
        )
End Sub

Public Sub OnGameSelected()
    Dim selectedId As Long
    EmulationStarted = False
    c8_Reset
    selectedId = frmMain.selector.ItemData(frmMain.selector.ListIndex)
    LoadGameFromResource selectedId
    EmulationStarted = True
End Sub

Public Sub OnFileSelected(file As String)
    EmulationStarted = False
    c8_Reset
    If c8_LoadPrg(file) Then
        EmulationStarted = True
    End If
End Sub

Sub Main()
    Dim elapsed As Double
    
    InitSelector
    InitKeyMap
    InitBeeper
        
    c8_Reset
'    c8_LoadPrg "z:\1-chip8-logo.ch8"
'    c8_LoadPrg "z:\2-ibm-logo.ch8"
'    c8_LoadPrg "z:\3-corax+.ch8"
'    c8_LoadPrg "z:\4-flags.ch8"
'    c8_LoadPrg "z:\5-quirks.ch8"
'    c8_LoadPrg "z:\6-keypad.ch8"
'    c8_LoadPrg "z:\7-beep.ch8"
'    EmulationStarted = True
    
    frmMain.Show
    SetUpPixels 64, 32, 0, 0
    With frmMain
        .pbContainer.Move (.Width - .pbContainer.Width) / 2 - 80, 400
        .selector.Move .pbContainer.Left, .pbContainer.Top + .pbContainer.height + 40, .pbContainer.Width
        .lblGuide.Move .selector.Left, .selector.Top + .selector.height + 40, .selector.Width
        .lblGuide.Caption = _
            "Select a game from the dropdown to start!" + vbCrLf + _
            "Try arrow keys and space for controls." + vbCrLf + _
            "Try keys 0123456789ABCDEF to see if they do anything."
        .cmdLoadFile.Move .lblGuide.Left, .lblGuide.Top + .lblGuide.height + 400, .lblGuide.Width
    End With
    
    frmMain.timer.Enabled = True
    StartTime = GetEpochFloat
    Do While Not ExitApp
        If EmulationStarted Then
            UpdateKeyPressed
            If c8_ExecInstructions(InstrsPerLoop) Then
                RequestRefresh = RequestRefresh + 1
            End If
        End If
        DoEvents
    Loop
    CleanupBeeper
    elapsed = GetEpochFloat - StartTime
'    MsgBox "Elapsed: " & elapsed & vbCrLf & "Frames: " & frames & vbCrLf & "FPS: " & (CDbl(frames) / elapsed)
End Sub

