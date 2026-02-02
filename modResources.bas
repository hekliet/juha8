Attribute VB_Name = "modResources"
Option Explicit

Public Sub LoadGameFromResource(id As Long)
    Dim buffer() As Byte
    buffer = LoadResData(id, "CUSTOM")
    c8_LoadFromByteArray buffer, &H200&
End Sub

Public Sub InitSelector()
    Dim titles As Variant
    Dim i As Long
    
    titles = Array( _
        "15PUZZLE", _
        "BLINKY", _
        "BLITZ", _
        "BRIX", _
        "CONNECT4", _
        "GUESS", _
        "HIDDEN", _
        "INVADERS", _
        "KALEID", _
        "MAZE", _
        "MERLIN", _
        "MISSILE", _
        "PONG2", _
        "PONG", _
        "PUZZLE", _
        "SYZYGY", _
        "TANK", _
        "TETRIS", _
        "TICTAC", _
        "UFO", _
        "VBRIX", _
        "VERS", _
        "WIPEOFF" _
    )
    For i = 0 To 22
        frmMain.selector.AddItem titles(i)
        frmMain.selector.ItemData(frmMain.selector.NewIndex) = 101 + i
    Next
End Sub
