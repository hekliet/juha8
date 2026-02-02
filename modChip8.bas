Attribute VB_Name = "modChip8"
Option Explicit

Const SecsPerFrame As Double = 1# / 60#

Dim Memory(0 To 4095) As Long
Dim Reg(0 To 15) As Long
Dim RegI As Long
Dim RegPC As Long
Dim Stack(0 To 15) As Long
Dim RegSP As Long
Dim RegDT As Long
Dim RegST As Long

Public c8_Display() As Long
Dim DisplayW As Long, DisplayH As Long
Dim RequestRefresh As Boolean

Public c8_AwaitingKey As Boolean
Dim KeyDestinationRegno As Long
Dim AwaitingKeyRelease As Long

Dim LastVBlank As Double
Dim VBlankElapsed As Double
Dim VBlankCounter As Long

Dim DRWStartX As Long
Dim DRWStartY As Long
Dim DRWHeight As Long
Dim DRWSpriteRequested As Boolean
Dim DRWLastVBlankCount As Long

Dim QuirkVFReset As Boolean
Dim QuirkMemory As Boolean
Dim QuirkDisplayWait As Boolean
Dim QuirkClipping As Boolean
Dim QuirkShifting As Boolean
Dim QuirkJumping As Boolean

Sub InitFontROM()
    Dim hexValues As Variant
    Dim i As Long
    
    hexValues = Array(&HF0, &H90, &H90, &H90, &HF0, _
                      &H20, &H60, &H20, &H20, &H70, _
                      &HF0, &H10, &HF0, &H80, &HF0, _
                      &HF0, &H10, &HF0, &H10, &HF0, _
                      &H90, &H90, &HF0, &H10, &H10, _
                      &HF0, &H80, &HF0, &H10, &HF0, _
                      &HF0, &H80, &HF0, &H90, &HF0, _
                      &HF0, &H10, &H20, &H40, &H40, _
                      &HF0, &H90, &HF0, &H90, &HF0, _
                      &HF0, &H90, &HF0, &H10, &HF0, _
                      &HF0, &H90, &HF0, &H90, &H90, _
                      &HE0, &H90, &HE0, &H90, &HE0, _
                      &HF0, &H80, &H80, &H80, &HF0, _
                      &HE0, &H90, &H90, &H90, &HE0, _
                      &HF0, &H80, &HF0, &H80, &HF0, _
                      &HF0, &H80, &HF0, &H80, &H80)
    
    For i = 0 To 5 * 16 - 1
        Memory(i) = hexValues(i)
    Next
End Sub

Function InitQuirkFlags(Optional mode As Long = 0)
    QuirkVFReset = True
    QuirkMemory = True
    QuirkDisplayWait = True
    QuirkClipping = True
    QuirkShifting = False
    QuirkJumping = False
End Function

Public Function c8_Reset(Optional mode As Long = 0)
    Dim i As Long
    
    BeeperStop
    
    For i = 0 To 4095: Memory(i) = 0: Next
    For i = 0 To 15: Reg(i) = 0: Next
    For i = 0 To 15: Stack(i) = 0: Next
    RegI = 0
    RegPC = &H200
    RegSP = -1
    RegDT = 0
    RegST = 0
    InitFontROM

    ReDim c8_Display(0 To 64 * 32 - 1) As Long
    DisplayW = 64
    DisplayH = 32
    RequestRefresh = False
    c8_AwaitingKey = False
    AwaitingKeyRelease = -1
    LastVBlank = 0
    VBlankElapsed = 0
    VBlankCounter = 0
    DRWSpriteRequested = False
    
    InitQuirkFlags mode
End Function

Public Function c8_LoadPrg(file As String) As Boolean
    Dim b As Byte
    Dim i As Long
    
    If Dir$(file) = vbNullString Then
        MsgBox "File does not exist!"
        c8_LoadPrg = False
        Exit Function
    End If
    
    If FileLen(file) > 3584 Then
        MsgBox "File is too large to be a CHIP8 program."
        c8_LoadPrg = False
        Exit Function
    End If
    
    Open file For Binary Access Read As #1
    i = &H200
    Do While Not EOF(1)
        Get #1, , b
        Memory(i) = b
        i = i + 1
    Loop
    Close #1
    c8_LoadPrg = True
End Function

Public Function c8_LoadFromByteArray(ByRef bytes() As Byte, baseAddr As Long)
    Dim i As Long
    Dim dest As Long
    dest = baseAddr
    For i = 0 To UBound(bytes)
        Memory(dest) = bytes(i)
        dest = dest + 1
    Next
End Function

'00E0 CLS
Sub CLS()
    Dim i As Long
    For i = 0 To DisplayW * DisplayH - 1
        c8_Display(i) = 0
    Next
End Sub

'00EE RET
Sub RET()
    Dim retaddr As Long
    
    '-2 because RegPC will be incremented.
    retaddr = Stack(RegSP) - 2
    RegSP = RegSP - 1
    RegPC = retaddr
End Sub

'1nnn JP addr
Sub JP(addr As Long)
    '-2 because RegPC will be incremented.
    RegPC = addr - 2
End Sub

'2nnn CALL addr
Sub CALL_(addr As Long)
    RegSP = RegSP + 1
    '+2 because the return address is after the CALL instruction.
    Stack(RegSP) = RegPC + 2
    '-2 because RegPC will be incremented.
    RegPC = addr - 2
End Sub

'3xkk SE Vx, byte
Sub SE(regno As Long, value As Long)
    If Reg(regno) = value Then RegPC = RegPC + 2
End Sub

'4xkk SNE Vx, byte
Sub SNE(regno As Long, value As Long)
    If Reg(regno) <> value Then RegPC = RegPC + 2
End Sub

'5xy0 SE Vx, Vy
Sub SE_reg(regno1 As Long, regno2 As Long)
    If Reg(regno1) = Reg(regno2) Then RegPC = RegPC + 2
End Sub

'6xkk LD Vx, byte
Sub LD(regno As Long, value As Long)
    Reg(regno) = value
End Sub

'7xkk ADD Vx, byte
Sub ADD_(regno As Long, value As Long)
    Reg(regno) = (Reg(regno) + value) And 255&
End Sub

'8xy0 LD Vx, Vy
Sub LD_reg(regno1 As Long, regno2 As Long)
    Reg(regno1) = Reg(regno2)
End Sub

'8xy1 OR Vx, Vy
Sub OR_(regno1 As Long, regno2 As Long)
    Reg(regno1) = Reg(regno1) Or Reg(regno2)
    If QuirkVFReset Then
        Reg(15) = 0
    End If
End Sub

'8xy2 AND Vx, Vy
Sub AND_(regno1 As Long, regno2 As Long)
    Reg(regno1) = Reg(regno1) And Reg(regno2)
    If QuirkVFReset Then
        Reg(15) = 0
    End If
End Sub

'8xy3 XOR Vx, Vy
Sub XOR_(regno1 As Long, regno2 As Long)
    Reg(regno1) = Reg(regno1) Xor Reg(regno2)
    If QuirkVFReset Then
        Reg(15) = 0
    End If
End Sub

'8xy4 ADD Vx, Vy
Sub ADD_reg(regno1 As Long, regno2 As Long)
    Dim result As Long
    result = Reg(regno1) + Reg(regno2)
    If result > 255& Then
        Reg(15) = 1
    Else
        Reg(15) = 0
    End If
    'Do not overwrite flag in VF.
    If regno1 < 15 Then
        Reg(regno1) = result And 255&
    End If
End Sub

'8xy5 SUB Vx, Vy
Sub SUB_(regno1 As Long, regno2 As Long)
    Dim result As Long
    result = Reg(regno1) - Reg(regno2)
    If result < 0 Then
        Reg(15) = 0
    Else
        Reg(15) = 1
    End If
    'Do not overwrite flag in VF.
    If regno1 < 15 Then
        Reg(regno1) = result And 255&
    End If
End Sub

'8x06 SHR Vx
Sub SHR(regno1 As Long, regno2 As Long)
    If QuirkShifting Then
        Reg(15) = Reg(regno1) And 1&
        'Do not overwrite flag in VF.
        If regno1 < 15 Then
            Reg(regno1) = Reg(regno1) \ 2
        End If
    Else
        Reg(15) = Reg(regno2) And 1&
        If regno1 < 15 Then
            Reg(regno1) = Reg(regno2) \ 2
        End If
    End If
End Sub

'8xy7 SUBN Vx, Vy
Sub SUBN(regno1 As Long, regno2 As Long)
    Dim result As Long
    result = Reg(regno2) - Reg(regno1)
    If result < 0 Then
        Reg(15) = 0
    Else
        Reg(15) = 1
    End If
    'Do not overwrite flag in VF.
    If regno1 < 15 Then
        Reg(regno1) = result And 255&
    End If
End Sub

'8x0E SHL Vx
Sub SHL(regno1 As Long, regno2 As Long)
    If QuirkShifting Then
        If (Reg(regno1) And &H80&) = &H80& Then
            Reg(15) = 1
        Else
            Reg(15) = 0
        End If
        'Do not overwrite flag in VF.
        If regno1 < 15 Then
            Reg(regno1) = (2& * Reg(regno1)) And 255&
        End If
    Else
        If (Reg(regno2) And &H80&) = &H80& Then
            Reg(15) = 1
        Else
            Reg(15) = 0
        End If
        If regno1 < 15 Then
            Reg(regno1) = (2& * Reg(regno2)) And 255&
        End If
    End If
End Sub

'9xy0 SNE Vx, V7
Sub SNE_reg(regno1 As Long, regno2 As Long)
    If Reg(regno1) <> Reg(regno2) Then RegPC = RegPC + 2
End Sub

'Annn LD I, addr
Sub LD_I(addr As Long)
    RegI = addr
End Sub

'Bnnn JP V0, addr
Sub JP_V0(regno As Long, addr As Long)
    Dim dest As Long
    If QuirkJumping Then
        dest = (addr + Reg(regno)) And &HFFF&
    Else
        dest = (addr + Reg(0)) And &HFFF&
    End If
    '-2 because RegPC will be incremented.
    RegPC = dest - 2
End Sub

'Cxkk RND Vx, byte
Sub RND_(regno As Long, value As Long)
    Reg(regno) = CLng(255.4 * Rnd()) And value
End Sub

'Dxyn DRW Vx, Vy, nibble
Sub DRW(regno1 As Long, regno2 As Long, height As Long)
    DRWStartX = Reg(regno1)
    DRWStartY = Reg(regno2)
    DRWHeight = height
    DRWLastVBlankCount = VBlankCounter
    DRWSpriteRequested = True
End Sub

'Ex9E SKP Vx
Sub SKP(regno As Long)
    If IsKeyPressed(Reg(regno)) Then
        RegPC = RegPC + 2
    End If
End Sub

'ExA1 SKNP Vx
Sub SKNP(regno As Long)
    If Not IsKeyPressed(Reg(regno)) Then
        RegPC = RegPC + 2
    End If
End Sub

'Fx07 LD Vx, DT
Sub LD_reg_DT(regno As Long)
    Reg(regno) = RegDT
End Sub

'Fx0A LD Vx, K
Sub LD_K(regno As Long)
    KeyDestinationRegno = regno
    c8_AwaitingKey = True
End Sub

'Fx15 LD DT, Vx
Sub LD_DT(regno As Long)
    RegDT = Reg(regno)
End Sub

'Fx18 LD ST, Vx
Sub LD_ST(regno As Long)
    RegST = Reg(regno)
    If RegST > 0 Then
        BeeperPlay
    End If
End Sub

'Fx1E ADD I, Vx
Sub ADD_I(regno As Long)
    RegI = (RegI + Reg(regno)) And &HFFF&
End Sub

'Fx29 LD I, sprite[Vx]
Sub LD_sprite(regno As Long)
    RegI = 5& * Reg(regno)
End Sub

'Fx33 LD [I], bcd(Vx)
Sub LD_bcd(regno As Long)
    Dim value As Long
    value = Reg(regno)
    Memory(RegI) = value \ 100
    Memory(RegI + 1) = (value \ 10) Mod 10
    Memory(RegI + 2) = value Mod 10
End Sub

'Fx55 ST [I], V0..Vx
Sub ST_regs(regno As Long)
    Dim i As Long
    Dim base As Long
    base = RegI
    For i = 0 To regno
        Memory(base + i) = Reg(i)
        If QuirkMemory Then
            RegI = RegI + 1
        End If
    Next
End Sub

'Fx65 LD V0..Vx, [I]
Sub LD_regs(regno As Long)
    Dim i As Long
    Dim base As Long
    base = RegI
    For i = 0 To regno
        Reg(i) = Memory(base + i)
        If QuirkMemory Then
            RegI = RegI + 1
        End If
    Next
End Sub

Sub ExecInstr()
    Dim b1 As Long, b2 As Long
    Dim inst As Long
    Dim nnn As Long, n As Long
    Dim x As Long, y As Long
    Dim kk As Long
    Dim op As Long
        
    b1 = Memory(RegPC)
    b2 = Memory(RegPC + 1)
    
    inst = 256& * b1 Or b2
    nnn = inst And &HFFF&
    n = nnn And 15&
    x = b1 And 15&
    y = b2 \ 16&
    kk = b2
    op = b1 \ 16&
            
    If inst = &HE0& Then
        CLS
    ElseIf inst = &HEE& Then
        RET
    ElseIf op = 1 Then
        JP nnn
    ElseIf op = 2 Then
        CALL_ nnn
    ElseIf op = 3 Then
        SE x, kk
    ElseIf op = 4 Then
        SNE x, kk
    ElseIf op = 5 Then
        SE_reg x, y
    ElseIf op = 6 Then
        LD x, kk
    ElseIf op = 7 Then
        ADD_ x, kk
    ElseIf op = 8 And n = 0 Then
        LD_reg x, y
    ElseIf op = 8 And n = 1 Then
        OR_ x, y
    ElseIf op = 8 And n = 2 Then
        AND_ x, y
    ElseIf op = 8 And n = 3 Then
        XOR_ x, y
    ElseIf op = 8 And n = 4 Then
        ADD_reg x, y
    ElseIf op = 8 And n = 5 Then
        SUB_ x, y
    ElseIf op = 8 And n = 6 Then
        SHR x, y
    ElseIf op = 8 And n = 7 Then
        SUBN x, y
    ElseIf op = 8 And n = 14 Then
        SHL x, y
    ElseIf op = 9 Then
        SNE_reg x, y
    ElseIf op = 10 Then
        LD_I nnn
    ElseIf op = 11 Then
        JP_V0 x, nnn
    ElseIf op = 12 Then
        RND_ x, kk
    ElseIf op = 13 Then
        DRW x, y, n
    ElseIf op = 14 And kk = &H9E& Then
        SKP x
    ElseIf op = 14 And kk = &HA1& Then
        SKNP x
    ElseIf op = 15 And kk = 7 Then
        LD_reg_DT x
    ElseIf op = 15 And kk = 10 Then
        LD_K x
    ElseIf op = 15 And kk = &H15& Then
        LD_DT x
    ElseIf op = 15 And kk = &H18& Then
        LD_ST x
    ElseIf op = 15 And kk = &H1E& Then
        ADD_I x
    ElseIf op = 15 And kk = &H29& Then
        LD_sprite x
    ElseIf op = 15 And kk = &H33& Then
        LD_bcd x
    ElseIf op = 15 And kk = &H55& Then
        ST_regs x
    ElseIf op = 15 And kk = &H65& Then
        LD_regs x
    End If
    
    RegPC = RegPC + 2
End Sub

Sub UpdateVBlank()
    Dim now As Double
    
    now = GetEpochFloat
    VBlankElapsed = VBlankElapsed + now - LastVBlank
    
    Do While VBlankElapsed >= SecsPerFrame
        If RegDT > 0 Then
            RegDT = RegDT - 1
        End If
        If RegST >= 0 Then
            RegST = RegST - 1
            If RegST <= 0 Then
                BeeperStop
            End If
        End If
        VBlankCounter = (VBlankCounter + 1&) And &H7FFFFFFF
        VBlankElapsed = VBlankElapsed - SecsPerFrame
    Loop
    
    LastVBlank = now
End Sub

Sub DrawSprite()
    Dim startx As Long, starty As Long
    Dim x As Long, y As Long
    Dim scrptr As Long
    Dim spriteptr As Long
    Dim spriteb As Long
    Dim collision As Boolean
    
    spriteptr = RegI
    collision = False
    startx = DRWStartX Mod DisplayW
    starty = DRWStartY Mod DisplayH
    For y = starty To starty + DRWHeight - 1
        If QuirkClipping And (y >= DisplayH) Then GoTo SkipDrawing
        
        spriteb = Memory(spriteptr)
        For x = startx To startx + 7
            If QuirkClipping And (x >= DisplayW) Then GoTo SkipRow
            scrptr = DisplayW * (y Mod DisplayH) + (x Mod DisplayW)
            If (spriteb And &H80&) = &H80& Then
                c8_Display(scrptr) = c8_Display(scrptr) Xor 1
                If c8_Display(scrptr) = 0 Then
                    collision = True
                End If
            End If
            spriteb = 2& * spriteb
        Next
SkipRow:
        spriteptr = spriteptr + 1
    Next
    
SkipDrawing:
    If collision Then
        Reg(15) = 1
    Else
        Reg(15) = 0
    End If
    
    RequestRefresh = True
End Sub

'Returns True if RequestRefresh is True
Public Function c8_ExecInstructions(count As Long) As Boolean
    Dim i As Long
    Dim code As Long
    For i = 0 To count - 1
        If c8_AwaitingKey Then
            code = GetAnyKey
            If code <> -1 Then
                'Complete Fx0A instruction
                Reg(KeyDestinationRegno) = code
                AwaitingKeyRelease = code
                c8_AwaitingKey = False
            End If
        ElseIf AwaitingKeyRelease > -1 Then
            If Not IsKeyPressed(AwaitingKeyRelease) Then
                AwaitingKeyRelease = -1
            End If
        ElseIf DRWSpriteRequested Then
            If (Not QuirkDisplayWait) Or VBlankCounter > DRWLastVBlankCount Then
                DrawSprite
                DRWSpriteRequested = False
            End If
        Else
            ExecInstr
        End If
    Next
    
    If LastVBlank = 0 Then
        LastVBlank = GetEpochFloat
    End If
    UpdateVBlank
    
    c8_ExecInstructions = RequestRefresh
End Function
