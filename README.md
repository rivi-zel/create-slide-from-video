# CreateSlideFromVideo v1.1

Turns a video into a slide show: it keeps one frame every 3 seconds and writes a new video
from them, using ffmpeg. Also here: **Kosher Slides Player**, a page you open in a browser.
Full instructions: `CreateSlideFromVideo v1.1 Instructions.pdf`.

## Use it (Windows)

Drag a video file onto `CreateSlideFromVideo v1.1.cmd`. It writes `<name>_slide.<ext>`
next to the original video.

- To change the interval, edit `secondsperframe` (in seconds) at the top of the `.cmd`.
- Keep `ffmpeg.exe`, `ffprobe.exe` and `ffplay.exe` in the same folder as the `.cmd`.

`Kosher Slides Player v2.3.html`: open it in Chrome or Edge.

## Files

| File | What it is |
| --- | --- |
| `CreateSlideFromVideo v1.1.cmd` | The drag-and-drop script |
| `ffmpeg.exe`, `ffprobe.exe`, `ffplay.exe` | FFmpeg for Windows (third-party, about 81 MB each) |
| `Kosher Slides Player v2.3.html` | The slide player page |
| `CreateSlideFromVideo v1.1 Instructions.pdf` | Instructions |
