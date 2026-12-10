# Create Slides from Video v2.4

Turns a video into a slide show: it keeps one picture every few seconds and writes a new video
from them, using ffmpeg. Also here: **Kosher Slides Player**, a page you open in a browser.

## Use it (Windows)

Drag one or more video files onto `CreateSlidesfromVideo v2.4.cmd`. A black window opens:

| Key | What it does |
| --- | --- |
| Enter | Start |
| 1 | Split the result into several files (each with its own sound) |
| 2 | Pictures come in moving, a different way for every picture |
| 3 | Name of the new file (opens a small window where Hebrew letters type right to left) |
| 4 | Seconds for every picture (3, 2, 1.5 ...) |

Without changes it writes `<name>_slide.<ext>` next to the original video, one picture every
3 seconds. The starting values are at the top of the `.cmd`.

Under the choices the window shows about how big the new file will be. It works that out while
the menu is open, from a few short pieces of the video, so the number appears after a few seconds
and gets better for a while; there is no need to wait for it. While the slides are made, the window
shows how much is done and about how long is left.

Keep `ffmpeg.exe` in the same folder as the `.cmd`. When a newer ffmpeg is published, the tool
downloads it by itself; if the download is blocked or fails, it continues with the one it has.

`ffmpeg.exe` is not in this repository, because it is over GitHub's 100 MB limit for one file.
The first time the script runs without it, it downloads ffmpeg (about 115 MB) by itself.

## Files

| File | What it is |
| --- | --- |
| `CreateSlidesfromVideo v2.4.cmd` | The drag-and-drop script |
| `CreateSlidesfromVideo v2.4 Instructions.pdf` | Instructions in Yiddish, with the changelog |
| `ffmpeg.exe` | FFmpeg for Windows (third-party, about 110 MB; downloaded by the script, not in git) |
| `About ffmpeg.txt`, `ffmpeg LICENSE.txt` | Where ffmpeg comes from, and its license |
| `Kosher Slides Player v2.3.html` | The slide player page: open it in Chrome or Edge |
