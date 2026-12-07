# VB6 VideoPlayer

VB6 VideoPlayer is a simple, lightweight VB6 class that connects to the native Windows video subsystem and plays video directly onto a window.
It is intended for use in classic VB6 applications that need in-place video rendering without extra chrome or container frames.
The class only supports video formats that the host Windows installation natively supports (DirectShow and its installed codecs).
Attempting to open or play unsupported files will raise an error.

---

## Supported formats

Files are played through Windows' DirectShow media player (the MCI "mpegvideo" device), which handles the most formats.
If DirectShow cannot open a file, the player falls back to the device Windows chooses from the file extension.

Tested on clean Windows 7 and on Windows 10 and 11: WMV, MPEG and MPG video, and audio-only files (MP3, WMA, WAV, MIDI), which play their sound only.
Other formats depend on the codecs installed on the computer: for example AVI files whose codecs are not installed cannot be played.
MP4, MOV, WebM and MKV are not supported, because Windows' MCI cannot open them.

---

## Key points / Philosophy

- Minimal, VB6-friendly class-object API.
- Plays video directly into any window.
- Uses only native Windows video support — no bundled codec or transcoding layers.

---

## Requirements

- Visual Basic 6.
- Windows with DirectShow (included in every Windows version since Windows 2000).

---

## Limitations

- Only plays files supported natively by the Windows installation. Unsupported files will cause an error when opened.
- No built-in controls (play/pause buttons, progress bars). The class provides programmatic control only.
- Not a full media framework — no subtitle parsing, no advanced audio routing, no transcoding, no format conversion.

---

## Interface

Datatypes referenced:
- VideoSize: the size of the video, like the size of a window: Width and Height, in pixels.
- Multimedia_Command: enumeration of available commands: Open, Close, Play, Pause, Stop, Rewind

### Properties

- **hWndParent** (Long)  
  The window handle (hWnd) of the parent window where the video will be rendered. It must be set before a file is opened.
  Changing it while a file is open moves the video to the new window; setting it to 0 closes the file.

- **FileName** (String)  
  A full path to a local video file. The file must be supported by the Windows installation.
  Assigning a different FileName closes the file that is open.

- **VideoSize** (VideoSize datatype)  
  Read-only. The size of the video as it is shown in the parent window. 0 x 0 when no file is open, or when the file has no picture (audio only).

- **hWndVideo** (Long)  
  Read-only. The window handle of the video window inside the parent window. 0 when no file is open, or when the file has no picture (audio only).

- **Left**, **Top**, **Width**, **Height** (Long)  
  The rectangle, in pixels of the parent window, that the video is shown in. They are applied when a file is opened.
  After changing them while a file is open, call ResizeVideo() to apply them.
  If Width or Height is 0, the video is shown at its own size at Left, Top.

- **Length** (Long)  
  Read-only. The length of the open video in milliseconds. 0 when no file is open.

- **Position** (Long)  
  The current playback position in milliseconds. 0 when no file is open.
  Setting it seeks to the requested position, clamped to 0 – Length. If the video was playing, playback continues from the new position.

- **Stretch** (Boolean)  
  If True, the video is stretched to fill the rectangle exactly. If False, the video keeps its aspect ratio: it is made as large as fits inside the rectangle and centred in it.
  Call ResizeVideo() to apply a change while a file is open.

- **Command** (Multimedia_Command datatype)  
  Set this property to issue one of the available commands to the player. Give one command at a time:
  - Open — open the file set in FileName
  - Close — close the file
  - Play — start or resume playback. Opens the file first if needed. When the video has finished playing, Play starts again from the beginning.
  - Pause — pause playback, keeping the position
  - Stop — stop playback and go back to the beginning
  - Rewind — go back to the beginning; keeps playing if the video was playing.

Length and Position only work while a file is open (after Open, or Play, which opens the file if needed).

### Errors

- Open (and Play when it has to open the file) raises error 5 if hWndParent is 0, and error 53 "File not found" if FileName is not an existing file.
- If Windows cannot open or play the file (for example an unsupported format), the error number is vbObjectError + the MCI error code, with Windows' description of the error. A file that cannot be opened is left closed.

### Methods

- **ResizeVideo**()  
  After modifying Left/Top/Width/Height or Stretch, call ResizeVideo() to apply them to the open video.
  Changing these properties alone has no effect on an open video until this method is invoked.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)