VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VideoPlayer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Dim m_FileName As String
Dim m_hWndParent As Long
Dim m_Stretch As Boolean
Dim m_VideoWidth As Long
Dim m_VideoHeight As Long
Dim m_Left As Long
Dim m_Top As Long
Dim m_Width As Long
Dim m_Height As Long
Dim m_hWndVideo As Long

Dim DeviceID As Long

Private Declare Function mciSendCommand Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, ByRef dwParam2 As Any) As Long
Private Declare Function mciGetErrorString Lib "winmm.dll" Alias "mciGetErrorStringA" (ByVal dwError As Long, ByVal lpstrBuffer As String, ByVal uLength As Long) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, lpRect As AVIRECT) As Long
Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long

Private Const DIRECTSHOW_DEVICE As String = "mpegvideo"
Private Const MCIERR_NO_WINDOW As Long = 346

Private Const ERR_SOURCE As String = "Video_Control.VideoPlayer"
Private Const ERR_INVALID_CALL As Long = 5
Private Const ERR_FILE_NOT_FOUND As Long = 53

Public Property Get FileName() As String
  FileName = m_FileName
End Property
Public Property Get hWndParent() As Long
  hWndParent = m_hWndParent
End Property
Public Property Get Stretch() As Boolean
  Stretch = m_Stretch
End Property
Public Property Get VideoSize() As VideoSize
  Dim vRect As AVIRECT
  If IsFileOpen Then
    If Not m_hWndVideo = 0 Then
      GetClientRect m_hWndVideo, vRect
      With VideoSize
        .Width = vRect.Right
        .Height = vRect.Bottom
      End With
    End If
  End If
End Property
Public Property Get Left() As Long
  Left = m_Left
End Property
Public Property Get Top() As Long
  Top = m_Top
End Property
Public Property Get Width() As Long
  Width = m_Width
End Property
Public Property Get Height() As Long
  Height = m_Height
End Property
Public Property Get hWndVideo() As Long
  hWndVideo = m_hWndVideo
End Property
Public Property Get Length() As Long
  Dim cLength As Long
  If IsFileOpen Then
    If GetStatus(MCI_STATUS_LENGTH, cLength) Then
      Length = cLength
    End If
  End If
End Property
Public Property Get Position() As Long
  Dim cPosition As Long
  Dim cLength As Long
  If IsFileOpen Then
    If GetStatus(MCI_STATUS_POSITION, cPosition) Then
      cLength = Length
      If cPosition < 0 Then
        cPosition = 0
      ElseIf cPosition > cLength Then
        cPosition = cLength
      End If
      Position = cPosition
    End If
  End If
End Property


Public Property Let FileName(New_FileName As String)
  If Not StrComp(m_FileName, New_FileName, vbTextCompare) = 0 Then
    'A different file: the open one no longer matches FileName.
    CloseFile
  End If
  m_FileName = New_FileName
End Property
Public Property Let hWndParent(New_hWndParent As Long)
  If Not m_hWndParent = New_hWndParent Then
    m_hWndParent = New_hWndParent
    If IsFileOpen Then
      If m_hWndParent = 0 Then
        'The video needs a window to play in.
        CloseFile
      ElseIf Not m_hWndVideo = 0 Then
        SetParent m_hWndVideo, m_hWndParent
        MoveVideoWindow
      End If
    End If
  End If
End Property
Public Property Let Stretch(New_Stretch As Boolean)
  If Not m_Stretch = New_Stretch Then
    m_Stretch = New_Stretch
  End If
End Property
Public Property Let Left(New_Left As Long)
  If Not m_Left = New_Left Then
    m_Left = New_Left
  End If
End Property
Public Property Let Top(New_Top As Long)
  If Not m_Top = New_Top Then
    m_Top = New_Top
  End If
End Property
Public Property Let Width(New_Width As Long)
  If Not m_Width = New_Width Then
    m_Width = New_Width
  End If
End Property
Public Property Let Height(New_Height As Long)
  If Not m_Height = New_Height Then
    m_Height = New_Height
  End If
End Property
Public Property Let Position(New_Position As Long)
  Dim cPosition As Long
  Dim cLength As Long
  Dim cWasPlaying As Boolean
  If IsFileOpen Then
    cPosition = New_Position
    cLength = Length
    If cPosition < 0 Then
      cPosition = 0
    ElseIf cPosition > cLength Then
      cPosition = cLength
    End If
    'MCI stops playback on a seek: resume it afterwards.
    cWasPlaying = IsPlaying
    SeekTo cPosition
    If cWasPlaying Then
      PlayFromCurrent
    End If
  End If
End Property
Public Property Let Command(New_Command As MULTIMEDIA_COMMAND)
  Select Case New_Command
    Case MULTIMEDIA_COMMAND.mcOpen
      OpenFile
    Case MULTIMEDIA_COMMAND.mcClose
      CloseFile
    Case MULTIMEDIA_COMMAND.mcPlay
      PlayVideo
    Case MULTIMEDIA_COMMAND.mcPause
      PauseVideo
    Case MULTIMEDIA_COMMAND.mcStop
      StopVideo
    Case MULTIMEDIA_COMMAND.mcRewind
      RewindVideo
  End Select
End Property

Public Sub ResizeVideo()
  MoveVideoWindow
End Sub

Private Function IsFileOpen() As Boolean
  IsFileOpen = Not (DeviceID = 0)
End Function

Private Function GetStatus(ByVal Item As Long, Value As Long) As Boolean
  Dim cParms As MCI_STATUS_PARMS
  cParms.dwItem = Item
  If mciSendCommand(DeviceID, MCI_STATUS, MCI_WAIT Or MCI_STATUS_ITEM, cParms) = 0 Then
    Value = cParms.dwReturn
    GetStatus = True
  End If
End Function

Private Function IsPlaying() As Boolean
  Dim cMode As Long
  If IsFileOpen Then
    If GetStatus(MCI_STATUS_MODE, cMode) Then
      IsPlaying = (cMode = MCI_MODE_PLAY)
    End If
  End If
End Function

Private Sub RaiseMciError(ByVal ErrorCode As Long)
  Dim cText As String
  Dim cEnd As Long
  cText = String$(256, vbNullChar)
  If Not mciGetErrorString(ErrorCode, cText, Len(cText)) = 0 Then
    cEnd = InStr(cText, vbNullChar)
    If cEnd > 0 Then
      cText = Left$(cText, cEnd - 1)
    End If
  Else
    cText = "MCI error " & ErrorCode
  End If
  Err.Raise vbObjectError + ErrorCode, ERR_SOURCE, cText
End Sub

Private Sub CheckResult(ByVal Result As Long)
  If Not Result = 0 Then
    RaiseMciError Result
  End If
End Sub

'Opens m_FileName on the given device type (vbNullString: from the file extension).
'Returns the MCI result; sets DeviceID when it succeeds.
Private Function TryOpen(ByVal DeviceType As String) As Long
  Dim cOpenParms As MCI_DGV_OPEN_PARMS
  Dim cFlags As Long
  With cOpenParms
    .dwCallback = 0
    .wDeviceID = 0
    .lpstrDeviceType = DeviceType
    .lpstrElementName = m_FileName
    .lpstrAlias = vbNullString
    .dwStyle = WS_CHILD
    .hWndParent = m_hWndParent
  End With
  cFlags = MCI_WAIT Or MCI_OPEN_ELEMENT Or MCI_DGV_OPEN_PARENT Or MCI_DGV_OPEN_WS
  If Len(DeviceType) > 0 Then
    cFlags = cFlags Or MCI_OPEN_TYPE
  End If
  TryOpen = mciSendCommand(0, MCI_OPEN, cFlags, cOpenParms)
  If TryOpen = 0 Then
    DeviceID = cOpenParms.wDeviceID
  End If
End Function

Private Sub OpenFile()
  Dim cSetParms As MCI_SET_PARMS
  Dim cWindowParms As MCI_DGV_WINDOW_PARMS
  Dim cStatusParms As MCI_DGV_STATUS_PARMS
  Dim cResult As Long
  CloseFile
  If m_hWndParent = 0 Then
    Err.Raise ERR_INVALID_CALL, ERR_SOURCE, "hWndParent must be set before a file can be opened."
  End If
  If Not FileExists(m_FileName) Then
    Err.Raise ERR_FILE_NOT_FOUND, ERR_SOURCE, "File not found: " & m_FileName
  End If
  'DirectShow plays the most formats. If it can't open the file, let Windows
  'pick the device from the file extension (its error is the more useful one).
  If Not TryOpen(DIRECTSHOW_DEVICE) = 0 Then
    CheckResult TryOpen(vbNullString)
  End If
  'Length and Position are in milliseconds, whatever the device's default unit is.
  cSetParms.dwTimeFormat = MCI_FORMAT_MILLISECONDS
  cResult = mciSendCommand(DeviceID, MCI_SET, MCI_WAIT Or MCI_SET_TIME_FORMAT, cSetParms)
  If cResult = 0 Then
    With cWindowParms
      .dwCallback = 0
      .hWnd = 0
      .nCmdShow = SW_SHOW
      .lpstrText = vbNullString
    End With
    cResult = mciSendCommand(DeviceID, MCI_WINDOW, MCI_WAIT Or MCI_DGV_WINDOW_STATE, cWindowParms)
  End If
  If cResult = 0 Then
    cStatusParms.dwItem = MCI_DGV_STATUS_HWND
    cResult = mciSendCommand(DeviceID, MCI_STATUS, MCI_WAIT Or MCI_STATUS_ITEM, cStatusParms)
    If cResult = 0 Then
      m_hWndVideo = cStatusParms.dwReturn
    End If
  End If
  If cResult = MCIERR_NO_WINDOW Then
    'A file without a picture (MP3, MIDI, ...): play the sound only.
    cResult = 0
    m_hWndVideo = 0
  End If
  If Not cResult = 0 Then
    'Don't keep a half-opened file.
    CloseFile
    RaiseMciError cResult
  End If
  MoveVideoWindow
End Sub

Private Sub CloseFile()
  Dim cParms As MCI_GENERIC_PARMS
  'Closing the device also stops playback and destroys the video window.
  If IsFileOpen Then
    mciSendCommand DeviceID, MCI_CLOSE, MCI_WAIT, cParms
    DeviceID = 0
  End If
  m_hWndVideo = 0
End Sub

Private Sub SeekTo(ByVal NewPosition As Long)
  Dim cParms As MCI_SEEK_PARMS
  cParms.dwTo = NewPosition
  CheckResult mciSendCommand(DeviceID, MCI_SEEK, MCI_WAIT Or MCI_TO, cParms)
End Sub

Private Sub SeekToStart()
  Dim cParms As MCI_SEEK_PARMS
  CheckResult mciSendCommand(DeviceID, MCI_SEEK, MCI_WAIT Or MCI_SEEK_TO_START, cParms)
End Sub

Private Sub PlayFromCurrent()
  Dim cParms As MCI_PLAY_PARMS
  CheckResult mciSendCommand(DeviceID, MCI_PLAY, 0, cParms)
End Sub

Private Sub PlayVideo()
  Dim cPosition As Long
  Dim cLength As Long
  If Not IsFileOpen Then
    OpenFile
  End If
  If GetStatus(MCI_STATUS_POSITION, cPosition) Then
    If GetStatus(MCI_STATUS_LENGTH, cLength) Then
      If cLength > 0 And cPosition >= cLength Then
        'Finished: play again from the start.
        SeekToStart
      End If
    End If
  End If
  PlayFromCurrent
End Sub

Private Sub PauseVideo()
  Dim cParms As MCI_GENERIC_PARMS
  If IsFileOpen Then
    CheckResult mciSendCommand(DeviceID, MCI_PAUSE, MCI_WAIT, cParms)
  End If
End Sub

Private Sub StopVideo()
  Dim cParms As MCI_GENERIC_PARMS
  If IsFileOpen Then
    CheckResult mciSendCommand(DeviceID, MCI_STOP, MCI_WAIT, cParms)
    SeekToStart
  End If
End Sub

Private Sub RewindVideo()
  Dim cWasPlaying As Boolean
  If IsFileOpen Then
    cWasPlaying = IsPlaying
    SeekToStart
    If cWasPlaying Then
      PlayFromCurrent
    End If
  End If
End Sub

Private Sub MoveVideoWindow()
  Dim vParms As MCI_DGV_RECT_PARMS
  Dim vWidth As Long
  Dim vHeight As Long
  Dim vScale As Double
  If IsFileOpen Then
    If Not m_hWndVideo = 0 Then
      'For MCI_WHERE, Right and Bottom hold the width and height.
      If mciSendCommand(DeviceID, MCI_WHERE, MCI_WAIT Or MCI_DGV_WHERE_SOURCE, vParms) = 0 Then
        vWidth = vParms.rc.Right
        vHeight = vParms.rc.Bottom
      End If
      If m_Width <= 0 Or m_Height <= 0 Then
        'No rectangle given: show the video at its own size.
        MoveWindow m_hWndVideo, m_Left, m_Top, vWidth, vHeight, 1
      ElseIf m_Stretch Or vWidth <= 0 Or vHeight <= 0 Then
        MoveWindow m_hWndVideo, m_Left, m_Top, m_Width, m_Height, 1
      Else
        'Keep the aspect ratio: as large as fits, centred in the rectangle.
        vScale = m_Width / vWidth
        If m_Height / vHeight < vScale Then
          vScale = m_Height / vHeight
        End If
        vWidth = CLng(vWidth * vScale)
        vHeight = CLng(vHeight * vScale)
        MoveWindow m_hWndVideo, m_Left + (m_Width - vWidth) \ 2, m_Top + (m_Height - vHeight) \ 2, vWidth, vHeight, 1
      End If
    End If
  End If
End Sub

Private Sub Class_Terminate()
  CloseFile
End Sub
