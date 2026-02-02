VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmMain 
   AutoRedraw      =   -1  'True
   Caption         =   "Juha-8"
   ClientHeight    =   7650
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10350
   ClipControls    =   0   'False
   HasDC           =   0   'False
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7650
   ScaleWidth      =   10350
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog filereq 
      Left            =   8400
      Top             =   2520
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdLoadFile 
      Caption         =   "Load from file"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   4
      Top             =   3000
      Width           =   5775
   End
   Begin VB.ComboBox selector 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   360
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1200
      Width           =   5655
   End
   Begin VB.PictureBox pbContainer 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   360
      ScaleHeight     =   975
      ScaleWidth      =   975
      TabIndex        =   0
      Top             =   120
      Width           =   975
      Begin VB.Label pxl 
         Appearance      =   0  'Flat
         BackColor       =   &H80000012&
         ForeColor       =   &H80000008&
         Height          =   135
         Index           =   0
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   135
      End
   End
   Begin VB.Timer timer 
      Enabled         =   0   'False
      Interval        =   15
      Left            =   9720
      Top             =   120
   End
   Begin VB.Label lblGuide 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   360
      TabIndex        =   3
      Top             =   1800
      Width           =   7455
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdLoadFile_Click()
    With filereq
        .Filter = "All Files (*.*)|*.*"
        .FilterIndex = 1
        .CancelError = False
        .FileName = ""
        .ShowOpen
        
        If .FileName <> "" Then
            OnFileSelected .FileName
        End If
    End With
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ExitApp = True
End Sub

Private Sub selector_Click()
    OnGameSelected
    pbContainer.SetFocus
End Sub
        
Private Sub selector_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyUp, vbKeyDown, vbKeyPageUp, vbKeyPageDown, vbKeyHome, vbKeyEnd
            KeyCode = 0
    End Select
End Sub

Private Sub timer_Timer()
    TimerProc
End Sub
